//! `--check-config` names misspelled settings, never their values.

#![allow(clippy::unwrap_used)]

use std::process::Command;

#[test]
fn an_unknown_setting_is_named_without_its_value() {
    let output = Command::new(env!("CARGO_BIN_EXE_m365-mcp"))
        .arg("--check-config")
        .env_clear()
        .env("M365_MCP_TENANT_ID", "00000001-0000-4000-8000-000000000001")
        .env("M365_MCP_CLIENT_SECRT", "hidden-value")
        .output()
        .unwrap();
    assert!(output.status.success());
    let stdout = String::from_utf8_lossy(&output.stdout);
    assert!(
        stdout.starts_with(
            "Settings are valid.\nUnknown setting, ignored: M365_MCP_CLIENT_SECRT\nAddress:"
        ),
        "{stdout}"
    );
    assert!(!stdout.contains("hidden-value"), "{stdout}");
}
