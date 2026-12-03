use super::{ClientId, SERVER, Status, config, is_executable};
use std::env;
use std::ffi::OsString;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::thread;
use std::time::{Duration, Instant};

pub(super) struct Discovery {
    home: PathBuf,
    search_paths: Vec<PathBuf>,
    project: Option<PathBuf>,
    codex_home: Option<OsString>,
    claude_home: Option<OsString>,
    gemini_home: Option<OsString>,
    system_lookup: bool,
}

pub(super) struct Client<'a> {
    discovery: &'a Discovery,
    id: ClientId,
    cli: Option<PathBuf>,
}

impl Discovery {
    pub(super) fn from_environment(home: PathBuf) -> Self {
        let search_paths = env::var_os("PATH")
            .into_iter()
            .flat_map(|path| env::split_paths(&path).collect::<Vec<_>>());
        let common_paths = common_paths(&home);
        let mut discovery = Self::new(
            home,
            search_paths.chain(common_paths),
            env::current_dir().ok().as_deref(),
            env::var_os("CODEX_HOME"),
            env::var_os("CLAUDE_CONFIG_DIR"),
            env::var_os("GEMINI_CLI_HOME"),
        );
        discovery.system_lookup = true;
        discovery
    }

    pub(super) fn new(
        home: PathBuf,
        paths: impl IntoIterator<Item = PathBuf>,
        working_dir: Option<&Path>,
        codex_home: Option<OsString>,
        claude_home: Option<OsString>,
        gemini_home: Option<OsString>,
    ) -> Self {
        let project = working_dir
            .and_then(|dir| dir.canonicalize().ok())
            .and_then(|dir| {
                dir.ancestors()
                    .find(|root| root.join(".git").exists())
                    .map(Path::to_owned)
            });
        let search_paths = paths
            .into_iter()
            .filter(|path| {
                path.is_absolute()
                    && !path.ends_with("node_modules/.bin")
                    && !project.as_ref().is_some_and(|root| path.starts_with(root))
                    && path.canonicalize().is_ok_and(|resolved| {
                        resolved.is_dir()
                            && !resolved.ends_with("node_modules/.bin")
                            && !project
                                .as_ref()
                                .is_some_and(|root| resolved.starts_with(root))
                    })
            })
            .collect();
        Self {
            home,
            search_paths,
            project,
            codex_home,
            claude_home,
            gemini_home,
            system_lookup: false,
        }
    }

    pub(super) fn client(&self, id: ClientId) -> Option<Client<'_>> {
        let cli = self.executable(match id {
            ClientId::Codex => "codex",
            ClientId::Claude => "claude",
            ClientId::Antigravity => "agy",
            ClientId::Gemini => "gemini",
        });
        let detected = cli.is_some()
            || self.desktop_detected(id)
            || id == ClientId::Antigravity && self.executable("antigravity").is_some();
        detected.then_some(Client {
            discovery: self,
            id,
            cli,
        })
    }

    fn executable(&self, name: &str) -> Option<PathBuf> {
        #[cfg(windows)]
        let names = [format!("{name}.exe"), format!("{name}.cmd")];
        #[cfg(not(windows))]
        let names = [name.to_owned()];
        for name in &names {
            for directory in &self.search_paths {
                let path = directory.join(name);
                if fs::metadata(&path)
                    .is_ok_and(|metadata| metadata.is_file() && is_executable(&metadata))
                    && path.canonicalize().is_ok_and(|resolved| {
                        !self
                            .project
                            .as_ref()
                            .is_some_and(|root| resolved.starts_with(root))
                    })
                {
                    return Some(path);
                }
            }
        }
        None
    }

    #[cfg(target_os = "macos")]
    fn desktop_detected(&self, id: ClientId) -> bool {
        let bundles: &[&str] = match id {
            ClientId::Codex => &["Codex.app", "ChatGPT.app"],
            ClientId::Claude => &["Claude.app"],
            ClientId::Antigravity => &[
                "Antigravity.app",
                "Antigravity IDE.app",
                "Google Antigravity.app",
            ],
            ClientId::Gemini => &[],
        };
        [self.home.join("Applications")]
            .into_iter()
            .chain(self.system_lookup.then(|| PathBuf::from("/Applications")))
            .any(|directory| {
                bundles
                    .iter()
                    .any(|name| directory.join(name).join("Contents/Info.plist").is_file())
            })
    }

    #[cfg(windows)]
    fn desktop_detected(&self, id: ClientId) -> bool {
        let local = self.home.join("AppData/Local");
        let desktop_relative_paths: &[&str] = match id {
            ClientId::Codex => &["Codex/Codex.exe", "OpenAI/Codex/Codex.exe"],
            ClientId::Claude => &["Claude/Claude.exe", "Anthropic/Claude/Claude.exe"],
            ClientId::Antigravity => &[
                "Antigravity/Antigravity.exe",
                "Google/Antigravity/Antigravity.exe",
                "Antigravity IDE/Antigravity IDE.exe",
            ],
            ClientId::Gemini => &[],
        };
        let directories = [local.clone(), local.join("Programs")].into_iter().chain(
            self.system_lookup
                .then_some(["ProgramFiles", "ProgramFiles(x86)"])
                .into_iter()
                .flatten()
                .filter_map(absolute_env),
        );
        if directories.into_iter().any(|directory| {
            desktop_relative_paths
                .iter()
                .any(|path| directory.join(path).is_file())
        }) {
            return true;
        }
        let shortcuts: &[&str] = match id {
            ClientId::Codex => &["Codex.lnk", "ChatGPT.lnk"],
            ClientId::Claude => &["Claude.lnk"],
            ClientId::Antigravity => &["Antigravity.lnk", "Antigravity IDE.lnk"],
            ClientId::Gemini => &[],
        };
        let user_appdata = self
            .system_lookup
            .then(|| absolute_env("APPDATA"))
            .flatten()
            .unwrap_or_else(|| self.home.join("AppData/Roaming"));
        [user_appdata]
            .into_iter()
            .chain(
                self.system_lookup
                    .then(|| absolute_env("ProgramData"))
                    .flatten(),
            )
            .any(|appdata| {
                let menu = appdata.join("Microsoft/Windows/Start Menu/Programs");
                shortcuts
                    .iter()
                    .any(|shortcut| menu.join(shortcut).is_file())
            })
            || matches!(id, ClientId::Codex | ClientId::Claude) && has_windows_package(&local, id)
    }

    #[cfg(not(any(target_os = "macos", windows)))]
    fn desktop_detected(&self, id: ClientId) -> bool {
        if id != ClientId::Antigravity {
            return false;
        }
        [self.home.join(".local/share/applications")]
            .into_iter()
            .chain(
                self.system_lookup
                    .then_some([
                        PathBuf::from("/usr/share/applications"),
                        PathBuf::from("/usr/local/share/applications"),
                    ])
                    .into_iter()
                    .flatten(),
            )
            .any(|directory| {
                ["antigravity.desktop", "antigravity-ide.desktop"]
                    .iter()
                    .any(|name| directory.join(name).is_file())
            })
    }
}

impl Client<'_> {
    pub(super) fn settings_path(&self) -> Result<PathBuf, String> {
        let home = &self.discovery.home;
        match self.id {
            ClientId::Codex => Ok(profile_path(
                &self.discovery.codex_home,
                "CODEX_HOME",
                &home.join(".codex"),
            )?
            .join("config.toml")),
            ClientId::Claude => {
                Ok(
                    profile_path(&self.discovery.claude_home, "CLAUDE_CONFIG_DIR", home)?
                        .join(".claude.json"),
                )
            }
            ClientId::Gemini => {
                Ok(
                    profile_path(&self.discovery.gemini_home, "GEMINI_CLI_HOME", home)?
                        .join(".gemini/settings.json"),
                )
            }
            ClientId::Antigravity => Ok(home.join(".gemini/config/mcp_config.json")),
        }
    }

    pub(super) fn registration(&self, destination: &Path) -> Result<Option<bool>, String> {
        let path = self.settings_path()?;
        config::read(&path, self.id)?.registration(destination)
    }

    pub(super) fn register(&self, destination: &Path, replace: bool) -> Result<Status, String> {
        let path = self.settings_path()?;
        let settings = config::read(&path, self.id)?;
        match settings.registration(destination)? {
            Some(true) => return Ok(Status::AlreadyRegistered),
            Some(false) if !replace => return Ok(Status::Conflict),
            _ => {}
        }
        let entry = self
            .cli
            .as_ref()
            .filter(|cli| {
                // A Windows npm .cmd shim identifies the client, while the JSON/TOML
                // fallback preserves paths containing shell characters.
                let is_batch = cfg!(windows)
                    && cli
                        .extension()
                        .is_some_and(|extension| extension.eq_ignore_ascii_case("cmd"));
                self.id != ClientId::Antigravity && !is_batch
            })
            .map(|cli| self.generate_registration(cli, destination))
            .transpose()?;
        settings.write(destination, entry)?;
        Ok(Status::Registered)
    }

    fn generate_registration(
        &self,
        cli: &Path,
        destination: &Path,
    ) -> Result<config::Entry, String> {
        // The CLI exercises its official user-scope command in a temporary profile.
        // Only the verified entry is committed to the user's existing settings file.
        let profile = tempfile::tempdir()
            .map_err(|error| format!("Cannot create an isolated CLI profile: {error}"))?;
        let root = profile.path();
        let path =
            env::join_paths(&self.discovery.search_paths).map_err(|error| error.to_string())?;
        let mut command = Command::new(cli);
        command
            .env_clear()
            .current_dir(root)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .env("PATH", path)
            .env("HOME", root)
            .env("USERPROFILE", root)
            .env("XDG_CONFIG_HOME", root.join("config"))
            .env("XDG_DATA_HOME", root.join("data"))
            .env("XDG_CACHE_HOME", root.join("cache"))
            .env("TMPDIR", root)
            .env("TMP", root)
            .env("TEMP", root)
            .env("CI", "1")
            .env("DISABLE_TELEMETRY", "1")
            .env("DISABLE_AUTOUPDATER", "1");
        #[cfg(windows)]
        {
            use std::os::windows::process::CommandExt;
            for variable in ["SystemRoot", "WINDIR", "ProgramFiles", "ProgramFiles(x86)"] {
                if let Some(value) = env::var_os(variable) {
                    command.env(variable, value);
                }
            }
            command.creation_flags(0x08000000); // CREATE_NO_WINDOW
            command.env("APPDATA", root).env("LOCALAPPDATA", root);
        }
        let generated = match self.id {
            ClientId::Codex => {
                let codex = root.join(".codex");
                fs::create_dir(&codex).map_err(|error| error.to_string())?;
                command
                    .env("CODEX_HOME", &codex)
                    .args(["mcp", "add", SERVER, "--"])
                    .arg(destination);
                codex.join("config.toml")
            }
            ClientId::Claude => {
                command
                    .args([
                        "mcp",
                        "add",
                        "--scope",
                        "user",
                        "--transport",
                        "stdio",
                        SERVER,
                        "--",
                    ])
                    .arg(destination);
                root.join(".claude.json")
            }
            ClientId::Gemini => {
                command
                    .env("GEMINI_CLI_HOME", root)
                    .args([
                        "mcp",
                        "add",
                        "--scope",
                        "user",
                        "--transport",
                        "stdio",
                        SERVER,
                    ])
                    .arg(destination);
                root.join(".gemini/settings.json")
            }
            ClientId::Antigravity => {
                unreachable!("Antigravity uses its standalone MCP configuration")
            }
        };
        run(&mut command, self.id.name())?;
        config::read(&generated, self.id)?.generated_entry(destination)
    }
}

fn profile_path(
    custom: &Option<OsString>,
    variable: &str,
    default: &Path,
) -> Result<PathBuf, String> {
    let Some(path) = custom
        .as_ref()
        .filter(|value| !value.is_empty())
        .map(PathBuf::from)
    else {
        return Ok(default.to_owned());
    };
    if !path.is_absolute() {
        return Err(format!(
            "{variable} must be an absolute user configuration directory."
        ));
    }
    Ok(path)
}

fn run(command: &mut Command, client: &str) -> Result<(), String> {
    let mut process = command
        .spawn()
        .map_err(|error| format!("Cannot launch {client}: {error}"))?;
    let deadline = Instant::now() + Duration::from_secs(15);
    loop {
        match process.try_wait() {
            Ok(Some(status)) if status.success() => return Ok(()),
            Ok(Some(status)) => return Err(format!("{client} registration failed ({status}).")),
            Ok(None) if Instant::now() < deadline => thread::sleep(Duration::from_millis(25)),
            result => {
                let _ = process.kill();
                let _ = process.wait();
                return Err(match result {
                    Err(error) => format!("Cannot read {client} registration status: {error}"),
                    _ => format!("{client} registration timed out."),
                });
            }
        }
    }
}

fn common_paths(home: &Path) -> Vec<PathBuf> {
    #[cfg(windows)]
    {
        let local = home.join("AppData/Local");
        [
            home.join(".local/bin"),
            local.join("Microsoft/WinGet/Links"),
            local.join("agy/bin"),
        ]
        .into_iter()
        .chain(absolute_env("APPDATA").map(|path| path.join("npm")))
        .chain(
            absolute_env("ProgramFiles")
                .into_iter()
                .flat_map(|path| [path.join("nodejs"), path.join("Google/antigravity-cli")]),
        )
        .collect()
    }
    #[cfg(not(windows))]
    {
        let paths = [
            home.join(".local/bin"),
            home.join(".npm-global/bin"),
            home.join("bin"),
            "/usr/local/bin".into(),
            "/usr/bin".into(),
            "/bin".into(),
        ]
        .into_iter();
        #[cfg(target_os = "macos")]
        let paths = paths.chain(["/opt/homebrew/bin".into()]);
        #[cfg(target_os = "linux")]
        let paths = paths.chain(["/home/linuxbrew/.linuxbrew/bin".into()]);
        paths.collect()
    }
}

#[cfg(windows)]
fn absolute_env(name: &str) -> Option<PathBuf> {
    env::var_os(name)
        .map(PathBuf::from)
        .filter(|path| path.is_absolute())
}

#[cfg(windows)]
fn has_windows_package(local: &Path, id: ClientId) -> bool {
    let prefixes: &[&str] = match id {
        ClientId::Codex => &["OpenAI.Codex_", "OpenAI.ChatGPT-Desktop_"],
        ClientId::Claude => &["Claude_", "Anthropic.Claude_"],
        _ => return false,
    };
    local
        .join("Packages")
        .read_dir()
        .into_iter()
        .flatten()
        .flatten()
        .any(|entry| {
            prefixes
                .iter()
                .any(|prefix| entry.file_name().to_string_lossy().starts_with(prefix))
        })
}
