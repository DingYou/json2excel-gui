mod clients;
mod config;

use clients::{Client, Discovery};
use serde::{Deserialize, Serialize};
use std::fs::{self, File, Metadata};
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use tauri::{AppHandle, Manager};

const SERVER: &str = "json2excel";
#[cfg(windows)]
const BINARY: &str = "json2excel-mcp.exe";
#[cfg(not(windows))]
const BINARY: &str = "json2excel-mcp";

#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
pub(crate) enum ClientId {
    Codex,
    Claude,
    Antigravity,
    Gemini,
}

impl ClientId {
    const ALL: [Self; 4] = [Self::Codex, Self::Claude, Self::Antigravity, Self::Gemini];

    fn name(self) -> &'static str {
        match self {
            Self::Codex => "Codex",
            Self::Claude => "Claude Code",
            Self::Antigravity => "Google Antigravity",
            Self::Gemini => "Gemini CLI",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "snake_case")]
enum Status {
    Available,
    Registered,
    AlreadyRegistered,
    Conflict,
    Error,
}

#[derive(Serialize)]
pub(crate) struct Inspection {
    installed: bool,
    clients: Vec<ClientInspection>,
}

#[derive(Serialize)]
struct ClientInspection {
    id: ClientId,
    name: &'static str,
    status: Status,
    #[serde(skip_serializing_if = "Option::is_none")]
    detail: Option<String>,
}

#[derive(Deserialize)]
pub(crate) struct InstallRequest {
    clients: Vec<ClientId>,
    replace: Vec<ClientId>,
}

#[derive(Serialize)]
pub(crate) struct Installation {
    path: String,
    results: Vec<ClientResult>,
}

#[derive(Serialize)]
struct ClientResult {
    id: ClientId,
    status: Status,
    #[serde(skip_serializing_if = "Option::is_none")]
    detail: Option<String>,
}

#[tauri::command]
pub(crate) async fn inspect_mcp_installation(app: AppHandle) -> Result<Inspection, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let (discovery, destination) = app_paths(&app)?;
        inspect(&discovery, &destination)
    })
    .await
    .map_err(|error| error.to_string())?
}

#[tauri::command]
pub(crate) async fn install_mcp(
    app: AppHandle,
    request: InstallRequest,
) -> Result<Installation, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let (discovery, destination) = app_paths(&app)?;
        install(&discovery, &packaged_binary()?, &destination, request)
    })
    .await
    .map_err(|error| error.to_string())?
}

fn app_paths(app: &AppHandle) -> Result<(Discovery, PathBuf), String> {
    let home = app.path().home_dir().map_err(|error| error.to_string())?;
    let data = app
        .path()
        .app_local_data_dir()
        .map_err(|error| error.to_string())?;
    if !home.is_absolute() || !data.is_absolute() {
        return Err("Expected absolute user home and application data directories.".into());
    }
    Ok((
        Discovery::from_environment(home),
        data.join("mcp").join(BINARY),
    ))
}

fn packaged_binary() -> Result<PathBuf, String> {
    let gui = tauri::utils::platform::current_exe().map_err(|error| error.to_string())?;
    let source = gui.with_file_name(BINARY);
    if !file_metadata(&source)?.is_some_and(|metadata| is_executable(&metadata)) {
        return Err(format!(
            "The packaged MCP executable is missing or invalid ({source:?})."
        ));
    }
    Ok(source)
}

fn inspect(discovery: &Discovery, destination: &Path) -> Result<Inspection, String> {
    let installed = file_metadata(destination)?.is_some_and(|metadata| is_executable(&metadata));
    let clients = ClientId::ALL
        .into_iter()
        .filter_map(|id| {
            let client = discovery.client(id)?;
            let (status, detail) = match client.registration(destination) {
                Ok(None) => (Status::Available, None),
                Ok(Some(true)) => (Status::Registered, None),
                Ok(Some(false)) => (Status::Conflict, Some(conflict_detail(&client))),
                Err(error) => (Status::Error, Some(error)),
            };
            Some(ClientInspection {
                id,
                name: id.name(),
                status,
                detail,
            })
        })
        .collect();
    Ok(Inspection { installed, clients })
}

fn install(
    discovery: &Discovery,
    source: &Path,
    destination: &Path,
    request: InstallRequest,
) -> Result<Installation, String> {
    let path = destination
        .to_str()
        .ok_or("The MCP installation path must be valid Unicode.")?
        .to_owned();
    let parent = destination
        .parent()
        .ok_or("The MCP installation path has no directory.")?;
    fs::create_dir_all(parent)
        .map_err(|error| format!("Cannot create the MCP directory: {error}"))?;
    let lock_path = parent.join("install.lock");
    file_metadata(&lock_path)?;
    let lock = File::options()
        .read(true)
        .write(true)
        .create(true)
        .truncate(false)
        .open(&lock_path)
        .map_err(|error| format!("Cannot open the MCP installation lock: {error}"))?;
    lock.lock()
        .map_err(|error| format!("Cannot lock the MCP installation: {error}"))?;
    install_binary(source, destination)?;

    let mut results = Vec::new();
    for id in request.clients {
        if results.iter().any(|result: &ClientResult| result.id == id) {
            continue;
        }
        let result = discovery
            .client(id)
            .ok_or_else(|| format!("{} was not detected.", id.name()))
            .and_then(|client| {
                match client.register(destination, request.replace.contains(&id))? {
                    Status::Conflict => Ok((Status::Conflict, Some(conflict_detail(&client)))),
                    status => Ok((status, None)),
                }
            });
        let (status, detail) = result.unwrap_or_else(|error| (Status::Error, Some(error)));
        results.push(ClientResult { id, status, detail });
    }
    Ok(Installation { path, results })
}

fn conflict_detail(client: &Client<'_>) -> String {
    match client.settings_path() {
        Ok(path) => format!("A different registration named {SERVER} exists in {path:?}."),
        Err(error) => error,
    }
}

fn install_binary(source: &Path, destination: &Path) -> Result<(), String> {
    let bytes = fs::read(source)
        .map_err(|error| format!("Cannot read the packaged MCP executable: {error}"))?;
    if bytes.is_empty() {
        return Err("The packaged MCP executable is empty.".into());
    }
    let existing = file_metadata(destination)?;
    if existing
        .as_ref()
        .is_some_and(|metadata| metadata.len() == bytes.len() as u64 && is_executable(metadata))
        && fs::read(destination).map_err(|error| error.to_string())? == bytes
    {
        return Ok(());
    }
    let staged = stage(destination, &bytes)?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        staged
            .as_file()
            .set_permissions(fs::Permissions::from_mode(0o700))
            .map_err(|error| error.to_string())?;
    }
    sync_staged(&staged, destination)?;
    publish(staged, destination, existing.is_some())
}

fn file_metadata(path: &Path) -> Result<Option<Metadata>, String> {
    match fs::symlink_metadata(path) {
        Ok(metadata) if metadata.is_file() => Ok(Some(metadata)),
        Ok(_) => Err(format!("Expected a regular file at {path:?}.")),
        Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(None),
        Err(error) => Err(format!("Cannot access {path:?}: {error}")),
    }
}

fn is_executable(metadata: &Metadata) -> bool {
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        metadata.permissions().mode() & 0o111 != 0
    }
    #[cfg(not(unix))]
    {
        metadata.is_file()
    }
}

fn stage(path: &Path, data: &[u8]) -> Result<tempfile::NamedTempFile, String> {
    let parent = path.parent().ok_or("Expected an absolute file path.")?;
    fs::create_dir_all(parent).map_err(|error| format!("Cannot create {parent:?}: {error}"))?;
    let mut file = tempfile::NamedTempFile::new_in(parent)
        .map_err(|error| format!("Cannot stage {path:?}: {error}"))?;
    file.write_all(data)
        .map_err(|error| format!("Cannot write staged file for {path:?}: {error}"))?;
    Ok(file)
}

fn sync_staged(file: &tempfile::NamedTempFile, path: &Path) -> Result<(), String> {
    file.as_file()
        .sync_all()
        .map_err(|error| format!("Cannot sync staged file for {path:?}: {error}"))
}

fn publish(file: tempfile::NamedTempFile, path: &Path, replace: bool) -> Result<(), String> {
    let result = if replace {
        file.persist(path)
    } else {
        file.persist_noclobber(path)
    };
    result
        .map(|_| ())
        .map_err(|error| format!("Cannot publish {path:?}: {}", error.error))
}

#[cfg(test)]
mod tests;
