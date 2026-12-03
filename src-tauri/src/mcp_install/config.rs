use super::{ClientId, SERVER, file_metadata, publish, stage, sync_staged};
use jsonc_parser::cst::{CstInputValue, CstNode, CstObject, CstObjectProp, CstRootNode};
use jsonc_parser::{ParseOptions, json};
use std::fs::{self, File};
use std::path::Path;
use toml_edit::{DocumentMut, Item, Table, value};

pub(super) struct Settings<'a> {
    path: &'a Path,
    id: ClientId,
    original: Option<String>,
    document: Document,
}

enum Document {
    Toml(DocumentMut),
    Json(CstRootNode),
}

pub(super) enum Entry {
    Toml(Item),
    Json(CstInputValue),
}

pub(super) fn read(path: &Path, id: ClientId) -> Result<Settings<'_>, String> {
    let original = read_file(path)?;
    let document = match id {
        ClientId::Codex => Document::Toml(
            original
                .as_deref()
                .unwrap_or("")
                .parse::<DocumentMut>()
                .map_err(|error| {
                    let offset = error.span().map(|range| range.start).unwrap_or(0);
                    invalid(path, &format!("invalid TOML at byte {offset}"))
                })?,
        ),
        _ => {
            let options = ParseOptions {
                allow_comments: id == ClientId::Gemini,
                allow_loose_object_property_names: false,
                allow_trailing_commas: false,
                allow_missing_commas: false,
                allow_single_quoted_strings: false,
                allow_hexadecimal_numbers: false,
                allow_unary_plus_numbers: false,
                allow_bare_decimal_point_numbers: false,
                allow_non_finite_numbers: false,
                allow_extended_string_escapes: false,
            };
            let root = CstRootNode::parse(original.as_deref().unwrap_or("{}\n"), &options)
                .map_err(|error| {
                    invalid(
                        path,
                        &format!("invalid JSON at line {}", error.line_display()),
                    )
                })?;
            if root.object_value().is_none() {
                return Err(invalid(path, "expected a JSON object"));
            }
            Document::Json(root)
        }
    };
    Ok(Settings {
        path,
        id,
        original,
        document,
    })
}

fn read_file(path: &Path) -> Result<Option<String>, String> {
    file_metadata(path)?
        .map(|_| fs::read_to_string(path).map_err(|error| format!("Cannot read {path:?}: {error}")))
        .transpose()
}

impl Settings<'_> {
    pub(super) fn registration(&self, destination: &Path) -> Result<Option<bool>, String> {
        match &self.document {
            Document::Toml(toml) => Ok(toml_entry(toml, self.path)?.map(|entry| {
                entry.as_table_like().is_some_and(|fields| {
                    fields
                        .get("command")
                        .and_then(Item::as_str)
                        .is_some_and(|path| Path::new(path) == destination)
                        && fields
                            .get("args")
                            .is_none_or(|args| args.as_array().is_some_and(|args| args.is_empty()))
                        && fields.get("url").is_none()
                })
            })),
            Document::Json(json) => {
                let Some(servers) = json_servers(json, self.path)? else {
                    return Ok(None);
                };
                let Some(entry) = json_property(&servers, SERVER, self.path)? else {
                    return Ok(None);
                };
                let Some(fields) = entry.value().and_then(|value| value.as_object()) else {
                    return Ok(Some(false));
                };
                let command = json_property(&fields, "command", self.path)?.and_then(json_string);
                let args = json_property(&fields, "args", self.path)?;
                let type_ = json_property(&fields, "type", self.path)?;
                let same = command.is_some_and(|command| Path::new(&command) == destination)
                    && args.is_none_or(|args| {
                        args.value()
                            .and_then(|value| value.as_array())
                            .is_some_and(|args| args.elements().is_empty())
                    })
                    && type_.is_none_or(|type_| json_string(type_).as_deref() == Some("stdio"))
                    && ["url", "httpUrl", "serverUrl"]
                        .iter()
                        .all(|field| fields.get(field).is_none());
                Ok(Some(same))
            }
        }
    }

    pub(super) fn generated_entry(&self, destination: &Path) -> Result<Entry, String> {
        if self.registration(destination)? != Some(true) {
            return Err(invalid(
                self.path,
                "CLI did not produce a user-scope registration",
            ));
        }
        match &self.document {
            Document::Toml(toml) => Ok(Entry::Toml(
                toml_entry(toml, self.path)?
                    .expect("verified registration")
                    .clone(),
            )),
            Document::Json(json) => {
                let value = json_servers(json, self.path)?
                    .expect("verified server map")
                    .get(SERVER)
                    .and_then(|entry| entry.value())
                    .expect("verified registration");
                serde_json::from_str::<serde_json::Value>(&value.to_string())
                    .map(to_cst)
                    .map(Entry::Json)
                    .map_err(|_| invalid(self.path, "invalid CLI registration JSON"))
            }
        }
    }

    pub(super) fn write(
        mut self,
        destination: &Path,
        generated: Option<Entry>,
    ) -> Result<(), String> {
        let command = destination
            .to_str()
            .ok_or("The MCP installation path must be valid Unicode.")?;
        let mut rendered = match &mut self.document {
            Document::Toml(toml) => {
                if !toml.contains_key("mcp_servers") {
                    let mut servers = Table::new();
                    servers.set_implicit(true);
                    toml.insert("mcp_servers", Item::Table(servers));
                }
                let servers = toml
                    .get_mut("mcp_servers")
                    .and_then(Item::as_table_like_mut)
                    .ok_or_else(|| invalid(self.path, "mcp_servers must be a TOML table"))?;
                let entry = match generated {
                    Some(Entry::Toml(entry)) => entry,
                    _ => {
                        let mut table = Table::new();
                        table.insert("command", value(command));
                        Item::Table(table)
                    }
                };
                servers.insert(SERVER, entry);
                toml.to_string()
            }
            Document::Json(root) => {
                let entry = match generated {
                    Some(Entry::Json(entry)) => entry,
                    _ if self.id == ClientId::Claude => {
                        json!({ "type": "stdio", "command": command, "args": [] })
                    }
                    _ => json!({ "command": command, "args": [] }),
                };
                if let Some(servers) = json_servers(root, self.path)? {
                    if let Some(existing) = json_property(&servers, SERVER, self.path)? {
                        existing.set_value(entry);
                    } else {
                        servers.append(SERVER, entry);
                    }
                } else {
                    root.object_value().expect("validated root object").append(
                        "mcpServers",
                        CstInputValue::Object(vec![(SERVER.to_owned(), entry)]),
                    );
                }
                root.to_string()
            }
        };
        // TOML's editor normalizes CRLF when parsing. Preserve the source's line endings.
        if self.id == ClientId::Codex
            && self
                .original
                .as_ref()
                .is_some_and(|original| original.contains("\r\n"))
        {
            rendered = rendered.replace('\n', "\r\n");
        }
        self.publish(&rendered)
    }

    fn publish(&self, rendered: &str) -> Result<(), String> {
        let staged = stage(self.path, rendered.as_bytes())?;
        if let Some(metadata) = file_metadata(self.path)? {
            // Replacing via rename only needs directory permissions. Respect a read-only file.
            if metadata.permissions().readonly() {
                return Err(format!("The configuration is read-only ({:?}).", self.path));
            }
            File::options()
                .write(true)
                .open(self.path)
                .and_then(|_| staged.as_file().set_permissions(metadata.permissions()))
                .map_err(|error| format!("Cannot write {:?}: {error}", self.path))?;
        }
        sync_staged(&staged, self.path)?;
        if read_file(self.path)? != self.original {
            return Err(format!(
                "Configuration changed during installation ({:?}). Try again.",
                self.path
            ));
        }
        publish(staged, self.path, self.original.is_some())
    }
}

fn invalid(path: &Path, problem: &str) -> String {
    format!("Cannot use {path:?}: {problem}.")
}

fn toml_entry<'a>(document: &'a DocumentMut, path: &Path) -> Result<Option<&'a Item>, String> {
    document
        .get("mcp_servers")
        .map(|servers| {
            servers
                .as_table_like()
                .ok_or_else(|| invalid(path, "mcp_servers must be a TOML table"))
                .map(|table| table.get(SERVER))
        })
        .transpose()
        .map(Option::flatten)
}

fn json_servers(document: &CstRootNode, path: &Path) -> Result<Option<CstObject>, String> {
    let root = document.object_value().expect("validated root object");
    json_property(&root, "mcpServers", path)?
        .map(|servers| {
            servers
                .value()
                .and_then(|value| value.as_object())
                .ok_or_else(|| invalid(path, "mcpServers must be a JSON object"))
        })
        .transpose()
}

fn json_property(
    object: &CstObject,
    name: &str,
    path: &Path,
) -> Result<Option<CstObjectProp>, String> {
    let mut matching = object
        .properties()
        .into_iter()
        .filter(|property| property.decoded_name().as_deref() == Some(name));
    let first = matching.next();
    if matching.next().is_some() {
        return Err(invalid(path, &format!("duplicate {name} field")));
    }
    Ok(first)
}

fn json_string(prop: CstObjectProp) -> Option<String> {
    prop.value()
        .as_ref()
        .and_then(CstNode::as_string_lit)?
        .decoded_value()
        .ok()
}

fn to_cst(value: serde_json::Value) -> CstInputValue {
    use serde_json::Value;
    match value {
        Value::Null => CstInputValue::Null,
        Value::Bool(value) => CstInputValue::Bool(value),
        Value::Number(value) => CstInputValue::Number(value.to_string()),
        Value::String(value) => CstInputValue::String(value),
        Value::Array(values) => CstInputValue::Array(values.into_iter().map(to_cst).collect()),
        Value::Object(fields) => CstInputValue::Object(
            fields
                .into_iter()
                .map(|(key, value)| (key, to_cst(value)))
                .collect(),
        ),
    }
}
