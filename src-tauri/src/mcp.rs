use crate::{export, output};
use rmcp::{
    ServerHandler, ServiceExt,
    handler::server::wrapper::Parameters,
    model::{CallToolResult, Implementation, ServerCapabilities, ServerConfig},
    schemars, tool, tool_handler, tool_router,
};
use same_file::Handle;
use schemars::JsonSchema;
use serde::Deserialize;
use serde_json::{Value, json};
use std::path::Path;

#[derive(Deserialize, JsonSchema)]
struct JsonSource {
    /// Absolute path to a local UTF-8 JSON file. Supply this or json_text.
    input_path: Option<String>,
    /// Original JSON text as a string, preserving numbers exactly. Supply this or input_path.
    json_text: Option<String>,
}

impl JsonSource {
    fn load(self) -> Result<(String, Option<Handle>), Value> {
        match (self.input_path, self.json_text) {
            (Some(path), None) => {
                let path = Path::new(&path);
                if !path.is_absolute() {
                    return Err(failure(
                        "invalid_input",
                        "input_path must be an absolute path.",
                    ));
                }
                output::read_source(path)
                    .map(|(content, handle)| (content, Some(handle)))
                    .map_err(|error| failure("invalid_input", error))
            }
            (None, Some(content)) => Ok((content, None)),
            _ => Err(failure(
                "invalid_input",
                "Supply exactly one of input_path or json_text.",
            )),
        }
    }
}

#[derive(Deserialize, JsonSchema)]
struct ConvertArguments {
    #[serde(flatten)]
    source: JsonSource,
    /// Absolute output path ending in .xlsx. Its parent directory must already exist.
    output_path: String,
    /// One or more dataset paths returned by inspect_json. Omit when there is one candidate.
    selected_paths: Option<Vec<String>>,
    /// Set to true to replace an existing output file. Defaults to false.
    #[serde(default)]
    overwrite: bool,
}

#[derive(Clone)]
struct JsonExcelServer;

#[tool_router]
impl JsonExcelServer {
    /// List dataset paths, row counts, and matrix flags. Supply exactly one JSON source.
    #[tool(annotations(read_only_hint = true, open_world_hint = false))]
    async fn inspect_json(&self, Parameters(source): Parameters<JsonSource>) -> CallToolResult {
        run_blocking(move || {
            let (content, _) = source.load()?;
            Ok(json!({ "candidates": candidates(&content)? }))
        })
        .await
    }

    /// Export selected JSON datasets to an Excel workbook. Supply exactly one JSON source.
    #[tool(annotations(destructive_hint = true, open_world_hint = false))]
    async fn json_to_excel(
        &self,
        Parameters(args): Parameters<ConvertArguments>,
    ) -> CallToolResult {
        run_blocking(move || {
            let output_path = Path::new(&args.output_path);
            if !output_path.is_absolute() {
                return Err(failure("invalid_output", "output_path must be an absolute path."));
            }

            let (content, source) = args.source.load()?;
            let selection = match args.selected_paths {
                Some(paths) if !paths.is_empty() => paths,
                Some(_) => {
                    return Err(failure("invalid_selection", "Select at least one dataset path."));
                }
                None => {
                    let candidates = candidates(&content)?;
                    match candidates.as_slice() {
                        [only] => vec![only.path.clone()],
                        [] => {
                            return Err(failure("no_datasets", "No dataset candidates found."));
                        }
                        _ => {
                            return Err(json!({
                                "code": "selection_required",
                                "message": "Choose one or more candidates in selected_paths and retry.",
                                "candidates": candidates,
                            }));
                        }
                    }
                }
            };

            let published = output::export(&content, output_path, &selection, source.as_ref(), |_| {
                args.overwrite
            })
            .map_err(|error| failure("conversion_failed", error))?;
            // A valid UTF-8 input path can point through a non-UTF-8 directory on Unix.
            Ok(json!({ "output_path": published.to_str().unwrap_or(&args.output_path) }))
        })
        .await
    }
}

#[tool_handler]
impl ServerHandler for JsonExcelServer {
    fn get_info(&self) -> ServerConfig {
        ServerConfig::new(ServerCapabilities::builder().enable_tools().build()).with_server_info(
            Implementation::new("json2excel-mcp", env!("CARGO_PKG_VERSION")),
        )
    }
}

fn candidates(content: &str) -> Result<Vec<export::ArrayFieldInfo>, Value> {
    export::fields(content).map_err(|error| failure("invalid_json", error))
}

fn failure(code: &str, message: impl AsRef<str>) -> Value {
    json!({ "code": code, "message": message.as_ref() })
}

async fn run_blocking(
    task: impl FnOnce() -> Result<Value, Value> + Send + 'static,
) -> CallToolResult {
    match tokio::task::spawn_blocking(task).await {
        Ok(Ok(result)) => CallToolResult::structured(result),
        Ok(Err(error)) => CallToolResult::structured_error(error),
        Err(error) => {
            CallToolResult::structured_error(failure("internal_error", error.to_string()))
        }
    }
}

pub async fn run_mcp() -> Result<(), Box<dyn std::error::Error>> {
    JsonExcelServer
        .serve(rmcp::transport::stdio())
        .await?
        .waiting()
        .await?;
    Ok(())
}
