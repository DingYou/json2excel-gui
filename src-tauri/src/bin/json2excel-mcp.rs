// Share the conversion source without linking the Tauri library and its GUI frameworks.
#[path = "../export.rs"]
mod export;
#[path = "../mcp.rs"]
mod mcp;
#[path = "../output.rs"]
mod output;

#[tokio::main(flavor = "current_thread")]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    mcp::run_mcp().await
}
