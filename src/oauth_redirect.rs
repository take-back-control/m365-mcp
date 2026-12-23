//! OAuth redirect-URI allowlisting with native-app custom schemes. Matching is
//! exact, except that a cleartext loopback entry matches on any port per
//! RFC 8252 §7.3.

use anyhow::{Context, Result};
use url::Url;

pub const ENV_OAUTH_REDIRECT_URIS: &str = "M365_MCP_OAUTH_REDIRECT_URIS";

pub const DEFAULT_REDIRECT_URIS: &[&str] = &[
    "cursor://anysphere.cursor-mcp/oauth/callback",
    "grokbot://mcp/oauth/callback",
    "http://localhost:8787/callback",
    "https://www.cursor.com/agents/mcp/oauth/callback",
    "https://claude.ai/api/mcp/auth_callback",
    "https://claude.com/api/mcp/auth_callback",
    // ChatGPT's connector callback, a hosted-client callback of the same kind
    // as the Claude ones above. ChatGPT uses it for servers that advertise
    // RFC 9207 `iss`, which this one does.
    "https://chatgpt.com/connector_platform_oauth_redirect",
];

const BLOCKED_SCHEMES: &[&str] = &["javascript", "data", "file", "vbscript", "blob", "about"];
const LOOPBACK_HOSTS: &[&str] = &["localhost", "127.0.0.1", "::1", "[::1]"];

pub fn parse_allowlist(raw: &str, key: &str) -> Result<Vec<String>> {
    let mut uris = Vec::new();
    for part in raw.split(',') {
        let uri = part.trim();
        if uri.is_empty() {
            continue;
        }
        validate_redirect_uri(uri, key)?;
        if !uris.iter().any(|existing| existing == uri) {
            uris.push(uri.to_owned());
        }
    }
    if uris.is_empty() {
        anyhow::bail!("{key} must contain at least one redirect URI");
    }
    Ok(uris)
}

pub fn merge_allowlist(extra: &[String]) -> Result<Vec<String>> {
    let mut result = Vec::new();
    for uri in DEFAULT_REDIRECT_URIS
        .iter()
        .copied()
        .chain(extra.iter().map(String::as_str))
    {
        validate_redirect_uri(uri, "redirect_uri")?;
        if !result.iter().any(|existing| existing == uri) {
            result.push(uri.to_owned());
        }
    }
    Ok(result)
}

pub fn is_allowed_redirect_uri(allowed: &[String], uri: &str) -> bool {
    let Ok(requested) = validate_redirect_uri(uri, "redirect_uri") else {
        return false;
    };
    allowed
        .iter()
        .any(|candidate| candidate == uri || loopback_port_matches(candidate, &requested))
}

/// RFC 8252 §7.3 requires the authorization server to accept any port on a
/// loopback redirect URI, because a native client binds a free port per run.
/// Only the port is relaxed, and only for cleartext loopback entries: scheme,
/// host, path and query must still match exactly, so `https` and private-scheme
/// entries keep full exact matching including their port.
fn loopback_port_matches(candidate: &str, requested: &Url) -> bool {
    if requested.scheme() != "http" {
        return false;
    }
    let Ok(entry) = Url::parse(candidate) else {
        return false;
    };
    if entry.scheme() != "http" {
        return false;
    }
    let Some(host) = entry.host_str() else {
        return false;
    };
    if !LOOPBACK_HOSTS.contains(&host.to_ascii_lowercase().as_str()) {
        return false;
    }
    entry.host_str() == requested.host_str()
        && entry.path() == requested.path()
        && entry.query() == requested.query()
}

pub fn validate_redirect_uri(uri: &str, key: &str) -> Result<Url> {
    if uri.is_empty() || uri.trim() != uri {
        anyhow::bail!(
            "{key} entries must be non-empty absolute URLs without surrounding whitespace"
        );
    }
    let url = Url::parse(uri).with_context(|| format!("invalid {key} redirect URI: {uri}"))?;
    let scheme = url.scheme().to_ascii_lowercase();
    if BLOCKED_SCHEMES.contains(&scheme.as_str()) {
        anyhow::bail!("{key} entries must not use dangerous schemes: {uri}");
    }
    if url.fragment().is_some() {
        anyhow::bail!("{key} entries must not contain URI fragments: {uri}");
    }
    if !url.username().is_empty() || url.password().is_some() {
        anyhow::bail!("{key} entries must not contain user info: {uri}");
    }

    match scheme.as_str() {
        "http" => {
            let host = url.host_str().unwrap_or_default().to_ascii_lowercase();
            if !LOOPBACK_HOSTS.contains(&host.as_str()) {
                anyhow::bail!(
                    "{key} http entries must be loopback (localhost / 127.0.0.1 / ::1): {uri}"
                );
            }
        }
        "https" => {
            if url.host_str().is_none() {
                anyhow::bail!("{key} entries must include a host: {uri}");
            }
        }
        _ => {
            if url.host_str().is_none() && url.path().trim_matches('/').is_empty() {
                anyhow::bail!("{key} custom-scheme entries must include a host or path: {uri}");
            }
        }
    }
    Ok(url)
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {
    use super::*;

    #[test]
    fn compiled_redirects_are_first_class() {
        let allowed = merge_allowlist(&[]).unwrap();
        for uri in DEFAULT_REDIRECT_URIS {
            assert!(is_allowed_redirect_uri(&allowed, uri), "{uri}");
        }
    }

    #[test]
    fn parse_allowlist_accepts_custom_schemes_at_boot() {
        let parsed =
            parse_allowlist(&DEFAULT_REDIRECT_URIS.join(","), ENV_OAUTH_REDIRECT_URIS).unwrap();
        assert_eq!(parsed.len(), DEFAULT_REDIRECT_URIS.len());
        assert!(parsed.iter().any(|uri| uri.starts_with("cursor://")));
        assert!(parsed.iter().any(|uri| uri.starts_with("grokbot://")));
    }

    #[test]
    fn cleartext_http_is_loopback_only() {
        assert!(validate_redirect_uri("http://localhost:8787/callback", "TEST").is_ok());
        assert!(validate_redirect_uri("http://127.0.0.1:8787/callback", "TEST").is_ok());
        assert!(validate_redirect_uri("http://evil.example/callback", "TEST").is_err());
    }

    #[test]
    fn fragments_and_userinfo_are_rejected() {
        assert!(validate_redirect_uri("https://claude.ai/cb#frag", "TEST").is_err());
        assert!(validate_redirect_uri("https://user@claude.ai/cb", "TEST").is_err());
    }

    #[test]
    fn loopback_entry_matches_any_port() {
        let allowed = vec!["http://localhost:8787/callback".to_owned()];
        assert!(is_allowed_redirect_uri(
            &allowed,
            "http://localhost:3118/callback"
        ));
        assert!(is_allowed_redirect_uri(
            &allowed,
            "http://localhost:8787/callback"
        ));
    }

    #[test]
    fn loopback_port_relaxation_keeps_the_path_exact() {
        let allowed = vec!["http://localhost:8787/callback".to_owned()];
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://localhost:3118/other"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://localhost:3118/callback/sub"
        ));
    }

    #[test]
    fn loopback_port_relaxation_does_not_cross_hosts() {
        let allowed = vec!["http://localhost:8787/callback".to_owned()];
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://127.0.0.1:3118/callback"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://[::1]:3118/callback"
        ));
        let both = vec![
            "http://localhost:8787/callback".to_owned(),
            "http://127.0.0.1:8787/callback".to_owned(),
        ];
        assert!(is_allowed_redirect_uri(
            &both,
            "http://127.0.0.1:3118/callback"
        ));
    }

    #[test]
    fn non_loopback_entries_keep_exact_port_matching() {
        let allowed = merge_allowlist(&[]).unwrap();
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "https://claude.ai:8443/api/mcp/auth_callback"
        ));
        assert!(is_allowed_redirect_uri(
            &allowed,
            "https://claude.ai/api/mcp/auth_callback"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "cursor://anysphere.cursor-mcp:8443/oauth/callback"
        ));
    }

    #[test]
    fn loopback_relaxation_does_not_reach_non_loopback_http() {
        let allowed = vec!["http://localhost:8787/callback".to_owned()];
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://evil.example:8787/callback"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "https://localhost:3118/callback"
        ));
    }

    /// The port relaxation is guarded on both sides: the requested URI must be
    /// cleartext and so must the allowlist entry. Without the entry-side guard
    /// an `https` loopback entry still has a loopback host, so it would relax
    /// into a cleartext `http` callback and downgrade an entry an operator
    /// wrote expecting TLS.
    #[test]
    fn an_https_loopback_entry_is_never_downgraded_to_cleartext() {
        let allowed = vec!["https://localhost:8443/callback".to_owned()];
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://localhost:3118/callback"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "http://localhost:8443/callback"
        ));
        assert!(is_allowed_redirect_uri(
            &allowed,
            "https://localhost:8443/callback"
        ));

        let loopback_v6 = vec!["https://[::1]:8443/callback".to_owned()];
        assert!(!is_allowed_redirect_uri(
            &loopback_v6,
            "http://[::1]:3118/callback"
        ));
    }

    #[test]
    fn allowlist_is_exact_match_only() {
        let allowed = merge_allowlist(&[]).unwrap();
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "cursor://anysphere.cursor-mcp/oauth/callback/"
        ));
        assert!(!is_allowed_redirect_uri(
            &allowed,
            "https://attacker.example/callback"
        ));
    }
}
