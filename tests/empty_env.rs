//! A variable that is set but empty, as in a copied `.env.example`, counts as
//! unset.

#![allow(clippy::unwrap_used)]

use std::process::Command;

#[test]
fn an_empty_url_and_listener_fall_back_to_their_defaults() {
    // The bad last variable ends the process before it listens, and is only
    // reached once the empty ones were accepted.
    let output = Command::new(env!("CARGO_BIN_EXE_m365-mcp"))
        .env_clear()
        .env("M365_MCP_TENANT_ID", "00000001-0000-4000-8000-000000000001")
        .env("M365_MCP_RESOURCE_URL", "")
        .env("M365_MCP_BIND_ADDR", "")
        .env("M365_MCP_SHAREPOINT", "bogus")
        .output()
        .unwrap();
    assert!(!output.status.success());
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(stderr.contains("M365_MCP_SHAREPOINT"), "{stderr}");
}
