use calamine::{Data, Reader, Xlsx, open_workbook};
use serde_json::{Value, json};
use std::fs;
use std::path::PathBuf;
use std::process::Stdio;
use std::time::Duration;
use tokio::io::{AsyncBufReadExt, AsyncWriteExt, BufReader, Lines};
use tokio::process::{Child, ChildStdin, ChildStdout, Command};
use tokio::time::timeout;

const TIMEOUT: Duration = Duration::from_secs(15);
const LONG_ID: &str = "123456789012345678901234567890";
const JSON: &str = r#"{"users":[{"id":123456789012345678901234567890}],"keys":["amount"],"values":[[9007199254740993],[2]]}"#;

struct Client {
    child: Child,
    stdin: ChildStdin,
    stdout: Lines<BufReader<ChildStdout>>,
    next_id: u64,
}

impl Client {
    async fn start(protocol_version: &str) -> Self {
        let mut child = Command::new(env!("CARGO_BIN_EXE_json2excel-mcp"))
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .kill_on_drop(true)
            .spawn()
            .unwrap();
        let stdin = child.stdin.take().unwrap();
        let stdout = BufReader::new(child.stdout.take().unwrap()).lines();
        let mut client = Self {
            child,
            stdin,
            stdout,
            next_id: 1,
        };
        let result = client
            .request(
                "initialize",
                json!({
                    "protocolVersion": protocol_version,
                    "capabilities": {},
                    "clientInfo": { "name": "json2excel-mcp-tests", "version": "0.1.0" },
                }),
            )
            .await;
        assert_eq!(result["protocolVersion"], protocol_version);
        assert_eq!(result["serverInfo"]["name"], "json2excel-mcp");
        assert!(result["capabilities"]["tools"].is_object());
        client
            .send(json!({ "jsonrpc": "2.0", "method": "notifications/initialized" }))
            .await;
        client
    }

    async fn send(&mut self, message: Value) {
        // Every message on the wire is one UTF-8 JSON line, including input text with newlines.
        let mut wire = serde_json::to_vec(&message).unwrap();
        wire.push(b'\n');
        timeout(TIMEOUT, self.stdin.write_all(&wire))
            .await
            .expect("server did not read request")
            .unwrap();
    }

    async fn request(&mut self, method: &str, params: Value) -> Value {
        let id = self.next_id;
        self.next_id += 1;
        self.send(json!({ "jsonrpc": "2.0", "id": id, "method": method, "params": params }))
            .await;
        let line = timeout(TIMEOUT, self.stdout.next_line())
            .await
            .expect("server did not answer")
            .unwrap()
            .expect("server closed stdout before answering");
        let mut response: Value = serde_json::from_str(&line).expect("stdout must carry only MCP");
        assert_eq!(response["id"], id);
        assert_eq!(response["jsonrpc"], "2.0");
        assert!(response["result"].is_object(), "{method}: {response}");
        response["result"].take()
    }

    async fn call(&mut self, name: &str, arguments: Value) -> Value {
        self.request(
            "tools/call",
            json!({ "name": name, "arguments": arguments }),
        )
        .await
    }

    async fn shutdown(self) {
        let Self {
            mut child,
            stdin,
            mut stdout,
            ..
        } = self;
        drop(stdin);
        assert!(
            timeout(TIMEOUT, child.wait())
                .await
                .expect("server did not terminate after stdin EOF")
                .unwrap()
                .success()
        );
        assert!(stdout.next_line().await.unwrap().is_none());
    }
}

fn content(result: &Value, is_error: bool) -> Value {
    assert_eq!(result["isError"], is_error, "{result}");
    assert_eq!(result["content"][0]["type"], "text");
    let text: Value = serde_json::from_str(result["content"][0]["text"].as_str().unwrap()).unwrap();
    if let Some(structured) = result.get("structuredContent") {
        assert_eq!(structured, &text);
    }
    text
}

#[tokio::test]
async fn stdio_inspects_candidates_and_exports_multiple_selected_sheets() {
    let temp = tempfile::tempdir().unwrap();
    let input = temp.path().join("input.json");
    let output = temp.path().join("result.xlsx");
    fs::write(&input, JSON).unwrap();
    let mut client = Client::start("2025-11-25").await;
    let result = client.request("tools/list", json!({})).await;
    let tools = result["tools"].as_array().unwrap();
    assert_eq!(tools.len(), 2);
    for (name, properties) in [
        ("inspect_json", &["input_path", "json_text"][..]),
        (
            "json_to_excel",
            &[
                "input_path",
                "json_text",
                "output_path",
                "overwrite",
                "selected_paths",
            ],
        ),
    ] {
        let tool = tools.iter().find(|tool| tool["name"] == name).unwrap();
        assert_eq!(tool["inputSchema"]["type"], "object");
        for property in properties {
            assert!(
                tool["inputSchema"]["properties"][property].is_object(),
                "{tool}"
            );
        }
    }

    let result = client
        .call("inspect_json", json!({ "input_path": input }))
        .await;
    let expected = json!({ "candidates": [
        { "path": "root/users", "count": 1, "is_matrix": false },
        { "path": "root/values", "count": 2, "is_matrix": true }
    ] });
    assert_eq!(result["structuredContent"], expected);
    assert_eq!(content(&result, false), expected);

    let result = client
        .call(
            "json_to_excel",
            json!({ "json_text": JSON, "output_path": output }),
        )
        .await;
    let data = content(&result, true);
    assert_eq!(data["code"], "selection_required");
    assert_eq!(data["candidates"], expected["candidates"]);
    assert!(!output.exists());

    let result = client
        .call(
            "json_to_excel",
            json!({
                "json_text": format!("\n{JSON}\n"),
                "output_path": output,
                "selected_paths": ["root/users", "root/values"],
            }),
        )
        .await;
    let data = content(&result, false);
    let published = PathBuf::from(data["output_path"].as_str().unwrap());
    assert!(published.is_absolute());
    assert_eq!(published, output.canonicalize().unwrap());
    let mut book: Xlsx<_> = open_workbook(published).unwrap();
    assert_eq!(book.sheet_names(), ["users", "values"]);
    assert_eq!(
        book.worksheet_range("users").unwrap()[(1, 0)],
        Data::String(LONG_ID.into())
    );
    assert_eq!(
        book.worksheet_range("values").unwrap()[(1, 0)],
        Data::String("9007199254740993".into())
    );
    client.shutdown().await;
}

#[tokio::test]
async fn stdio_rejects_invalid_input_and_keeps_existing_files_until_explicitly_replaced() {
    let temp = tempfile::tempdir().unwrap();
    let input = temp.path().join("input.xlsx");
    let alias = temp.path().join("alias.xlsx");
    let output = temp.path().join("result.xlsx");
    let json_text = r#"[{"status":"updated"}]"#;
    fs::write(&input, json_text).unwrap();
    fs::hard_link(&input, &alias).unwrap();
    fs::write(&output, "existing output").unwrap();
    let mut client = Client::start("2024-11-05").await;

    for (args, code) in [
        (json!({}), "invalid_input"),
        (
            json!({ "input_path": input, "json_text": json_text }),
            "invalid_input",
        ),
        (json!({ "input_path": "relative.json" }), "invalid_input"),
        (
            json!({ "input_path": temp.path().join("missing.json") }),
            "invalid_input",
        ),
        (json!({ "json_text": "{invalid" }), "invalid_json"),
    ] {
        let result = client.call("inspect_json", args).await;
        assert_eq!(content(&result, true)["code"], code);
    }
    let result = client
        .call("inspect_json", json!({ "json_text": "{}" }))
        .await;
    assert_eq!(content(&result, false), json!({ "candidates": [] }));

    for (args, code) in [
        (json!({ "output_path": output }), "invalid_input"),
        (
            json!({ "input_path": input, "json_text": json_text, "output_path": output }),
            "invalid_input",
        ),
        (
            json!({ "json_text": json_text, "output_path": "relative.xlsx" }),
            "invalid_output",
        ),
        (
            json!({ "json_text": "{invalid", "output_path": output }),
            "invalid_json",
        ),
        (
            json!({ "json_text": "{}", "output_path": output }),
            "no_datasets",
        ),
        (
            json!({ "json_text": json_text, "output_path": output, "selected_paths": [] }),
            "invalid_selection",
        ),
        (
            json!({ "json_text": json_text, "output_path": output, "selected_paths": ["root/missing"] }),
            "conversion_failed",
        ),
        (
            json!({ "input_path": input, "output_path": output }),
            "conversion_failed",
        ),
        (
            json!({ "input_path": input, "output_path": input, "overwrite": true }),
            "conversion_failed",
        ),
        (
            json!({ "input_path": input, "output_path": alias, "overwrite": true }),
            "conversion_failed",
        ),
    ] {
        let result = client.call("json_to_excel", args).await;
        assert_eq!(content(&result, true)["code"], code);
        assert_eq!(fs::read_to_string(&output).unwrap(), "existing output");
        assert_eq!(fs::read_to_string(&input).unwrap(), json_text);
        assert_eq!(fs::read_to_string(&alias).unwrap(), json_text);
    }

    let result = client
        .call(
            "json_to_excel",
            json!({ "input_path": input, "output_path": output, "overwrite": true }),
        )
        .await;
    assert_eq!(
        content(&result, false)["output_path"],
        json!(output.canonicalize().unwrap())
    );
    let mut book: Xlsx<_> = open_workbook(&output).unwrap();
    assert_eq!(book.sheet_names(), ["root"]);
    assert_eq!(
        book.worksheet_range("root").unwrap()[(1, 0)],
        Data::String("updated".into())
    );
    assert_eq!(fs::read_to_string(&input).unwrap(), json_text);
    client.shutdown().await;
}
