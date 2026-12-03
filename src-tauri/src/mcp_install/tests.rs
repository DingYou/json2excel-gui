use super::*;

struct Fixture {
    _root: tempfile::TempDir,
    home: PathBuf,
    tools: PathBuf,
    source: PathBuf,
    destination: PathBuf,
}

impl Fixture {
    fn new() -> Self {
        let root = tempfile::Builder::new()
            .prefix("json2excel fixtures ")
            .tempdir()
            .unwrap();
        let home = root.path().join("test home");
        let tools = root.path().join("installed tools");
        let source = root.path().join(BINARY);
        let destination = home.join("local data/mcp").join(BINARY);
        fs::create_dir(&home).unwrap();
        fs::create_dir(&tools).unwrap();
        fs::write(&source, b"version one").unwrap();
        Self {
            _root: root,
            home,
            tools,
            source,
            destination,
        }
    }

    fn discovery(&self) -> Discovery {
        Discovery::new(
            self.home.clone(),
            [self.tools.clone()],
            None,
            None,
            None,
            None,
        )
    }

    fn install(&self, clients: &[ClientId], replace: &[ClientId]) -> Installation {
        install(
            &self.discovery(),
            &self.source,
            &self.destination,
            request(clients, replace),
        )
        .unwrap()
    }

    fn write_home(&self, relative: &str, content: &str) -> PathBuf {
        let path = self.home.join(relative);
        fs::create_dir_all(path.parent().unwrap()).unwrap();
        fs::write(&path, content).unwrap();
        path
    }

    fn antigravity_desktop(&self) {
        #[cfg(target_os = "macos")]
        self.write_home("Applications/Antigravity.app/Contents/Info.plist", "");
        #[cfg(windows)]
        self.write_home("AppData/Local/Programs/Antigravity/Antigravity.exe", "");
        #[cfg(not(any(target_os = "macos", windows)))]
        self.write_home(".local/share/applications/antigravity.desktop", "");
    }

    #[cfg(unix)]
    fn cli(&self, name: &str, content: &str) {
        write_cli(&self.tools.join(name), content);
    }
}

fn request(clients: &[ClientId], replace: &[ClientId]) -> InstallRequest {
    InstallRequest {
        clients: clients.to_vec(),
        replace: replace.to_vec(),
    }
}

#[test]
fn installs_and_upgrades_without_selecting_clients() {
    let fixture = Fixture::new();
    assert!(
        !inspect(&fixture.discovery(), &fixture.destination)
            .unwrap()
            .installed
    );
    let installed = fixture.install(&[], &[]);
    assert_eq!(Path::new(&installed.path), fixture.destination);
    assert!(installed.results.is_empty());
    assert!(
        inspect(&fixture.discovery(), &fixture.destination)
            .unwrap()
            .installed
    );
    assert_eq!(fs::read(&fixture.destination).unwrap(), b"version one");

    let previous_modified = fs::metadata(&fixture.destination)
        .unwrap()
        .modified()
        .unwrap();
    fixture.install(&[], &[]);
    assert_eq!(
        fs::metadata(&fixture.destination)
            .unwrap()
            .modified()
            .unwrap(),
        previous_modified
    );

    fs::write(&fixture.source, b"version two").unwrap();
    fixture.install(&[], &[]);
    assert_eq!(fs::read(&fixture.destination).unwrap(), b"version two");
    fs::remove_file(&fixture.source).unwrap();
    assert!(
        install(
            &fixture.discovery(),
            &fixture.source,
            &fixture.destination,
            request(&[], &[])
        )
        .is_err()
    );
    assert_eq!(fs::read(&fixture.destination).unwrap(), b"version two");
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        assert_eq!(
            fs::metadata(&fixture.destination)
                .unwrap()
                .permissions()
                .mode()
                & 0o777,
            0o700
        );
    }
}

#[test]
fn detects_only_clients_with_installation_evidence() {
    let fixture = Fixture::new();
    fixture.write_home(".gemini/settings.json", "{}\n");
    fixture.write_home(".gemini/config/mcp_config.json", "{}\n");
    fixture.write_home(".claude.json", "{}\n");
    fixture.write_home(".codex/config.toml", "# leftover config\n");
    assert!(
        inspect(&fixture.discovery(), &fixture.destination)
            .unwrap()
            .clients
            .is_empty()
    );
    fixture.antigravity_desktop();
    let clients = inspect(&fixture.discovery(), &fixture.destination)
        .unwrap()
        .clients;
    assert_eq!(clients.len(), 1);
    assert_eq!(
        (clients[0].id, clients[0].status),
        (ClientId::Antigravity, Status::Available)
    );
}

#[cfg(windows)]
#[test]
fn npm_batch_launcher_registers_without_starting_a_shell() {
    let fixture = Fixture::new();
    let tools = fixture.tools.join("Alice (Work)");
    fs::create_dir(&tools).unwrap();
    fs::write(tools.join("gemini.cmd"), "@exit /b 42\r\n").unwrap();
    let profile = fixture.home.join("Profile (Work)");
    let path = profile.join(".gemini/settings.json");
    let discovery = Discovery::new(
        fixture.home.clone(),
        [tools],
        None,
        None,
        None,
        Some(profile.into_os_string()),
    );
    let result = install(
        &discovery,
        &fixture.source,
        &fixture.destination,
        request(&[ClientId::Gemini], &[]),
    )
    .unwrap();
    assert_eq!(result.results[0].status, Status::Registered);
    assert_eq!(
        config::read(&path, ClientId::Gemini)
            .unwrap()
            .registration(&fixture.destination)
            .unwrap(),
        Some(true)
    );
}

#[test]
fn antigravity_preserves_existing_services_and_requires_replacement_confirmation() {
    let fixture = Fixture::new();
    fixture.antigravity_desktop();
    let original = "{\n  \"setting\": true,\n  \"mcpServers\": {\n    \"existing\": { \"serverUrl\": \"https://example.com\" },\n    \"json2excel\": { \"command\": \"/different/program\" }\n  }\n}\n";
    let current = fixture.write_home(".gemini/config/mcp_config.json", original);
    assert_eq!(
        inspect(&fixture.discovery(), &fixture.destination)
            .unwrap()
            .clients[0]
            .status,
        Status::Conflict
    );
    let selected = [ClientId::Antigravity];
    assert_eq!(
        fixture.install(&selected, &[]).results[0].status,
        Status::Conflict
    );
    assert_eq!(fs::read_to_string(&current).unwrap(), original);
    assert_eq!(
        fixture.install(&selected, &selected).results[0].status,
        Status::Registered
    );
    let rendered = fs::read_to_string(&current).unwrap();
    assert!(rendered.contains("\"setting\": true,\n"));
    assert!(rendered.contains("\"existing\": { \"serverUrl\": \"https://example.com\" },\n"));
    fs::write(
        &fixture.source,
        b"upgraded despite already-registered client",
    )
    .unwrap();
    assert_eq!(
        fixture.install(&selected, &[]).results[0].status,
        Status::AlreadyRegistered
    );
    assert_eq!(
        fs::read(&fixture.destination).unwrap(),
        b"upgraded despite already-registered client"
    );
    assert_eq!(fs::read_to_string(&current).unwrap(), rendered);
}

#[test]
fn antigravity_desktop_creates_current_config_with_only_legacy_config_present() {
    let fixture = Fixture::new();
    fixture.antigravity_desktop();
    let original = r#"{"mcpServers":{"json2excel":{"command":"/unused/legacy"}}}"#;
    let legacy = fixture.write_home(".gemini/antigravity/mcp_config.json", original);
    let current = fixture.home.join(".gemini/config/mcp_config.json");
    assert!(!current.exists());
    assert_eq!(
        inspect(&fixture.discovery(), &fixture.destination)
            .unwrap()
            .clients[0]
            .status,
        Status::Available
    );
    assert_eq!(
        fixture.install(&[ClientId::Antigravity], &[]).results[0].status,
        Status::Registered
    );
    assert_eq!(fs::read_to_string(legacy).unwrap(), original);
    assert_eq!(
        config::read(&current, ClientId::Antigravity)
            .unwrap()
            .registration(&fixture.destination)
            .unwrap(),
        Some(true)
    );
}

#[test]
fn antigravity_prefers_current_path_and_untouched_invalid_config_is_reported() {
    let fixture = Fixture::new();
    fixture.antigravity_desktop();
    let malformed = "{ \"mcpServers\": [ incomplete";
    let legacy = fixture.write_home(".gemini/antigravity/mcp_config.json", "{}\n");
    let current = fixture.write_home(".gemini/config/mcp_config.json", malformed);
    let clients = inspect(&fixture.discovery(), &fixture.destination)
        .unwrap()
        .clients;
    assert_eq!(clients[0].status, Status::Error);
    let selected = [ClientId::Antigravity, ClientId::Gemini];
    let result = fixture.install(&selected, &selected);
    assert_eq!(result.results[0].status, Status::Error);
    assert_eq!(result.results[1].status, Status::Error);
    assert_eq!(fs::read_to_string(&current).unwrap(), malformed);
    assert_eq!(fs::read_to_string(&legacy).unwrap(), "{}\n");
    assert!(fixture.destination.is_file());
}

#[test]
fn concurrent_requests_install_and_register_once() {
    let fixture = Fixture::new();
    fixture.antigravity_desktop();
    let barrier = std::sync::Barrier::new(2);
    let install = || {
        barrier.wait();
        fixture.install(&[ClientId::Antigravity], &[]).results[0].status
    };
    let (first, second) = std::thread::scope(|scope| {
        let other = scope.spawn(install);
        (install(), other.join().unwrap())
    });
    let statuses = [first, second];
    assert!(statuses.contains(&Status::Registered));
    assert!(statuses.contains(&Status::AlreadyRegistered));
    assert_eq!(fs::read(&fixture.destination).unwrap(), b"version one");
}

#[test]
fn codex_merge_preserves_inline_tables_and_other_settings() {
    let fixture = Fixture::new();
    let path = fixture.write_home(
        ".codex/config.toml",
        "# keep this comment\nmodel = 'example'\nmcp_servers = { other = { command = 'keep-me' }, json2excel = { url = 'https://example.com' } }\n",
    );
    let settings = config::read(&path, ClientId::Codex).unwrap();
    assert_eq!(
        settings.registration(&fixture.destination).unwrap(),
        Some(false)
    );
    settings.write(&fixture.destination, None).unwrap();
    let rendered = fs::read_to_string(&path).unwrap();
    assert!(rendered.starts_with("# keep this comment\nmodel = 'example'\nmcp_servers = {"));
    assert!(rendered.contains("other = { command = 'keep-me' }"));
    assert_eq!(
        config::read(&path, ClientId::Codex)
            .unwrap()
            .registration(&fixture.destination)
            .unwrap(),
        Some(true)
    );
}

#[test]
fn direct_config_merge_refuses_a_concurrent_update_or_read_only_file() {
    let fixture = Fixture::new();
    let path = fixture.write_home(".gemini/settings.json", "{\"key\": true}\n");
    let initial = config::read(&path, ClientId::Gemini).unwrap();
    fs::write(&path, "{\"key\": false}\n").unwrap();
    assert!(
        initial
            .write(&fixture.destination, None)
            .unwrap_err()
            .contains("changed")
    );
    assert_eq!(fs::read_to_string(&path).unwrap(), "{\"key\": false}\n");
    let mut permissions = fs::metadata(&path).unwrap().permissions();
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        permissions.set_mode(0o400);
    }
    #[cfg(windows)]
    permissions.set_readonly(true);
    fs::set_permissions(&path, permissions).unwrap();
    let read_only = config::read(&path, ClientId::Gemini).unwrap();
    assert!(
        read_only
            .write(&fixture.destination, None)
            .unwrap_err()
            .contains("read-only")
    );
    assert_eq!(fs::read_to_string(&path).unwrap(), "{\"key\": false}\n");
}

#[cfg(unix)]
fn write_cli(path: &Path, content: &str) {
    use std::os::unix::fs::PermissionsExt;
    fs::create_dir_all(path.parent().unwrap()).unwrap();
    fs::write(path, content).unwrap();
    fs::set_permissions(path, fs::Permissions::from_mode(0o700)).unwrap();
}

#[cfg(unix)]
const CLI: &str = r#"#!/bin/sh
set -eu
[ "$(pwd -P)" = "$(cd "$HOME" && pwd -P)" ]
[ "$HOME" = "$USERPROFILE" ]
[ "$1" = "mcp" ] && [ "$2" = "add" ]
case "${0##*/}" in
  codex)
    [ "$3" = "json2excel" ] && [ "$4" = "--" ] && [ "$#" = 5 ]
    [ "$CODEX_HOME" = "$HOME/.codex" ] && [ -f "$5" ]
    printf '[mcp_servers.json2excel]\ncommand = "%s"\n' "$5" > "$CODEX_HOME/config.toml"
    ;;
  claude)
    [ "$3" = "--scope" ] && [ "$4" = "user" ] && [ "$5" = "--transport" ] && [ "$6" = "stdio" ]
    [ "$7" = "json2excel" ] && [ "$8" = "--" ] && [ "$#" = 9 ] && [ -f "$9" ]
    [ -z "${CLAUDE_CONFIG_DIR:-}" ]
    printf '{"mcpServers":{"json2excel":{"type":"stdio","command":"%s","args":[]}}}\n' "$9" > "$HOME/.claude.json"
    ;;
  gemini)
    [ "$3" = "--scope" ] && [ "$4" = "user" ] && [ "$5" = "--transport" ] && [ "$6" = "stdio" ]
    [ "$7" = "json2excel" ] && [ "$#" = 8 ] && [ -f "$8" ]
    [ "$GEMINI_CLI_HOME" = "$HOME" ]
    /bin/mkdir "$GEMINI_CLI_HOME/.gemini"
    printf '{"mcpServers":{"json2excel":{"command":"%s","args":[]}}}\n' "$8" > "$GEMINI_CLI_HOME/.gemini/settings.json"
    ;;
  *) exit 99 ;;
esac
"#;

#[cfg(unix)]
#[test]
fn official_cli_arguments_and_profiles_are_isolated_and_merge_only_the_target() {
    let fixture = Fixture::new();
    fixture.cli("codex", CLI);
    fixture.cli("claude", CLI);
    fixture.cli("gemini", CLI);
    let codex_path = fixture.write_home("custom codex/config.toml", "# user comment\r\nmodel = 'existing'\r\n\r\n[mcp_servers.other]\r\n# keep\r\ncommand = 'keep'\r\n");
    let claude_path = fixture.write_home("custom claude/.claude.json", "{\n  \"projects\": {\"/project\":{\"mcpServers\":{\"json2excel\":{\"command\":\"never-change\"}}}},\n  \"account\": { \"name\": \"local test\" }\n}\n");
    let gemini_path = fixture.write_home("custom gemini/.gemini/settings.json", "{\n  // comment\n  \"mcpServers\": {\n    // keep this entry\n    \"other\": { \"command\": \"keep\" }\n  },\n  \"big\": 9007199254740993\n}\n");
    let default_gemini = fixture.write_home(".gemini/settings.json", "{\"default\": true}\n");
    let discovery = Discovery::new(
        fixture.home.clone(),
        [fixture.tools.clone()],
        None,
        Some(codex_path.parent().unwrap().as_os_str().to_owned()),
        Some(claude_path.parent().unwrap().as_os_str().to_owned()),
        Some(fixture.home.join("custom gemini").into_os_string()),
    );
    let clients = [ClientId::Codex, ClientId::Claude, ClientId::Gemini];
    let installed = install(
        &discovery,
        &fixture.source,
        &fixture.destination,
        request(&clients, &[]),
    )
    .unwrap();
    for result in &installed.results {
        assert_eq!(
            result.status,
            Status::Registered,
            "{:?}: {:?}",
            result.id,
            result.detail
        );
    }
    let result = inspect(&discovery, &fixture.destination).unwrap();
    assert!(
        result
            .clients
            .iter()
            .all(|client| client.status == Status::Registered)
    );
    assert!(
        fs::read_to_string(codex_path)
            .unwrap()
            .contains("# keep\r\ncommand = 'keep'\r\n")
    );
    let claude = fs::read_to_string(claude_path).unwrap();
    assert!(claude.contains("\"json2excel\":{\"command\":\"never-change\"}"));
    assert!(claude.contains("\"account\": { \"name\": \"local test\" }"));
    let gemini = fs::read_to_string(gemini_path).unwrap();
    assert!(gemini.contains("// keep this entry\n    \"other\": { \"command\": \"keep\" }"));
    assert!(gemini.contains("\"big\": 9007199254740993"));
    assert_eq!(
        fs::read_to_string(default_gemini).unwrap(),
        "{\"default\": true}\n"
    );
    assert!(!fixture.home.join(".claude.json").exists());
    assert!(!fixture.home.join(".codex/config.toml").exists());
}

#[cfg(unix)]
#[test]
fn returns_per_client_error_without_mutating_the_config_when_cli_fails_or_writes_project_scope() {
    let fixture = Fixture::new();
    fixture.antigravity_desktop();
    fixture.cli(
        "claude",
        "#!/bin/sh\nprintf 'broken' > \"$HOME/.claude.json\"\nexit 33\n",
    );
    fixture.cli(
        "gemini",
        "#!/bin/sh\nprintf '{\"mcpServers\":{}}' > .mcp.json\nexit 0\n",
    );
    let claude_path = fixture.write_home(
        ".claude.json",
        "{\"mcpServers\":{\"json2excel\":{\"url\":\"https://example.com\"}}}\n",
    );
    let gemini_path = fixture.write_home(".gemini/settings.json", "{\"mcpServers\":{}}\n");
    let before_claude = fs::read(&claude_path).unwrap();
    let before_gemini = fs::read(&gemini_path).unwrap();
    let selected = [ClientId::Claude, ClientId::Gemini, ClientId::Antigravity];
    let installed = fixture.install(&selected, &selected);
    assert_eq!(
        installed
            .results
            .iter()
            .map(|result| result.status)
            .collect::<Vec<_>>(),
        [Status::Error, Status::Error, Status::Registered]
    );
    assert_eq!(fs::read(claude_path).unwrap(), before_claude);
    assert_eq!(fs::read(gemini_path).unwrap(), before_gemini);
    assert!(!fixture.home.join(".mcp.json").exists());
}

#[cfg(unix)]
#[test]
fn rejects_relative_or_project_local_path_entries_and_allows_root_launch_directory() {
    let fixture = Fixture::new();
    fixture.cli("gemini", CLI);
    let project = fixture.home.join("project");
    fs::create_dir_all(project.join(".git")).unwrap();
    let local = project.join("bin");
    let npm = fixture.home.join("other/node_modules/.bin");
    write_cli(&local.join("codex"), CLI);
    write_cli(&npm.join("claude"), CLI);
    std::os::unix::fs::symlink(local.join("codex"), fixture.tools.join("codex")).unwrap();
    let discovery = Discovery::new(
        fixture.home.clone(),
        [".".into(), local, npm, fixture.tools.clone()],
        Some(&project),
        None,
        None,
        None,
    );
    assert!(discovery.client(ClientId::Gemini).is_some());
    assert!(discovery.client(ClientId::Codex).is_none());
    assert!(discovery.client(ClientId::Claude).is_none());
    let discovery = Discovery::new(
        fixture.home.clone(),
        [fixture.tools.clone()],
        Some(Path::new("/")),
        None,
        None,
        None,
    );
    assert!(discovery.client(ClientId::Gemini).is_some());
}

#[cfg(unix)]
#[test]
fn refuses_symlink_config_and_relative_profile_override() {
    let fixture = Fixture::new();
    fixture.cli("codex", CLI);
    fixture.cli("gemini", CLI);
    let target = fixture.write_home("outside.json", "{\"original\": true}\n");
    fs::create_dir(fixture.home.join(".gemini")).unwrap();
    std::os::unix::fs::symlink(&target, fixture.home.join(".gemini/settings.json")).unwrap();
    let discovery = Discovery::new(
        fixture.home.clone(),
        [fixture.tools.clone()],
        None,
        Some("relative".into()),
        None,
        None,
    );
    let clients = inspect(&discovery, &fixture.destination).unwrap().clients;
    assert_eq!(
        clients
            .iter()
            .map(|client| client.status)
            .collect::<Vec<_>>(),
        [Status::Error, Status::Error]
    );
    let clients = [ClientId::Codex, ClientId::Gemini];
    let result = install(
        &discovery,
        &fixture.source,
        &fixture.destination,
        request(&clients, &clients),
    )
    .unwrap();
    assert!(
        result
            .results
            .iter()
            .all(|result| result.status == Status::Error)
    );
    assert_eq!(
        fs::read_to_string(&target).unwrap(),
        "{\"original\": true}\n"
    );
    assert!(
        fs::symlink_metadata(fixture.home.join(".gemini/settings.json"))
            .unwrap()
            .is_symlink()
    );
}
