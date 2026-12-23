//! Same-origin OAuth 2.0 proxy in front of the Entra tenant.

use std::collections::HashMap;
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

use axum::body::Body;
use axum::extract::{RawQuery, State};
use axum::http::{StatusCode, header};
use axum::response::{IntoResponse, Redirect, Response};
use rand::RngCore;
use tracing::warn;
use url::Url;

use crate::config::Config;
use crate::oauth_redirect::is_allowed_redirect_uri;

#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_mins` is newer than Rust 1.93.
const PENDING_TTL: Duration = Duration::from_secs(10 * 60);
const PENDING_CAP: usize = 2048;

#[derive(Clone)]
pub struct OAuthProxyState {
    inner: Arc<Inner>,
}

struct Inner {
    cfg: Config,
    http: reqwest::Client,
    pending: Mutex<HashMap<String, Pending>>,
    /// Guest tenants: fed the home refresh tokens this proxy relays, and the
    /// owner of the guest sign-ins that come back through `/oauth/callback`.
    guests: Option<crate::guest::GuestTokens>,
}

struct Pending {
    client_redirect_uri: String,
    client_state: Option<String>,
    created: Instant,
}

impl OAuthProxyState {
    pub fn new(cfg: Config) -> Self {
        let http = reqwest::Client::builder()
            .timeout(Duration::from_secs(15))
            .user_agent(concat!("m365-mcp/", env!("CARGO_PKG_VERSION")))
            .build()
            .unwrap_or_default();
        Self {
            inner: Arc::new(Inner {
                cfg,
                http,
                pending: Mutex::new(HashMap::new()),
                guests: None,
            }),
        }
    }

    /// The same proxy, feeding and serving `guests`. Called once at build
    /// time, before any request, so nothing pending can be lost.
    #[must_use]
    pub fn with_guests(self, guests: Option<crate::guest::GuestTokens>) -> Self {
        Self {
            inner: Arc::new(Inner {
                cfg: self.inner.cfg.clone(),
                http: self.inner.http.clone(),
                pending: Mutex::new(HashMap::new()),
                guests,
            }),
        }
    }

    fn insert(&self, state: String, pending: Pending) {
        if let Ok(mut entries) = self.inner.pending.lock() {
            if entries.len() >= PENDING_CAP {
                let now = Instant::now();
                entries.retain(|_, value| now.duration_since(value.created) < PENDING_TTL);
            }
            if entries.len() < PENDING_CAP {
                entries.insert(state, pending);
            } else {
                // Dropping here is silent to the client: it is redirected to
                // Entra, signs in, and only then fails at the callback with
                // "unknown or expired state". Say so at the point of loss, or
                // the log names the symptom and never the cause.
                warn!(
                    cap = PENDING_CAP,
                    "pending-state table full; dropped an authorization before redirecting to Entra"
                );
            }
        }
    }

    fn take(&self, state: &str) -> Option<Pending> {
        let pending = self.inner.pending.lock().ok()?.remove(state)?;
        (pending.created.elapsed() < PENDING_TTL).then_some(pending)
    }
}

fn random_state() -> String {
    let mut bytes = [0_u8; 24];
    rand::thread_rng().fill_bytes(&mut bytes);
    hex::encode(bytes)
}

fn parse_pairs(raw: &str) -> Vec<(String, String)> {
    url::form_urlencoded::parse(raw.as_bytes())
        .into_owned()
        .collect()
}

/// RFC 8707. Accepts the canonical `/mcp` resource and the bare origin, with or
/// without a trailing slash; anything else is a token meant for someone else.
fn resource_matches(cfg: &Config, requested: &str) -> bool {
    let requested = requested.trim_end_matches('/');
    requested.eq_ignore_ascii_case(&cfg.mcp_resource)
        || requested.eq_ignore_ascii_case(&cfg.resource_url)
}

fn oauth_error(status: StatusCode, error: &str, description: &str) -> Response {
    (
        status,
        axum::Json(serde_json::json!({
            "error": error,
            "error_description": description,
        })),
    )
        .into_response()
}

fn upstream_scope(cfg: &Config) -> String {
    std::iter::once("openid")
        .chain(std::iter::once("offline_access"))
        .chain(cfg.graph_scopes().iter().copied())
        .collect::<Vec<_>>()
        .join(" ")
}

/// Enforces the RFC 8707 resource indicator (when sent) and OAuth 2.1 PKCE,
/// returning the client's `code_challenge` on success.
fn resource_and_pkce(cfg: &Config, pairs: &[(String, String)]) -> Result<String, Box<Response>> {
    let value = |key: &str| {
        pairs
            .iter()
            .find(|(candidate, _)| candidate == key)
            .map(|(_, value)| value.as_str())
    };
    if let Some(requested) = value("resource")
        && !resource_matches(cfg, requested)
    {
        // The value is the caller's, unauthenticated; the reason is enough.
        warn!(
            endpoint = "authorize",
            status = 400,
            reason = "resource_mismatch",
            "rejected resource indicator"
        );
        return Err(Box::new(oauth_error(
            StatusCode::BAD_REQUEST,
            "invalid_target",
            "resource must be https://<this host>/mcp",
        )));
    }
    // OAuth 2.1: PKCE is not optional, and only S256 is advertised.
    let Some(code_challenge) = value("code_challenge").filter(|value| !value.is_empty()) else {
        warn!(
            endpoint = "authorize",
            "rejected client without a PKCE code_challenge"
        );
        return Err(Box::new(oauth_error(
            StatusCode::BAD_REQUEST,
            "invalid_request",
            "code_challenge is required; this server only issues codes to PKCE clients",
        )));
    };
    if !value("code_challenge_method")
        .unwrap_or("S256")
        .eq_ignore_ascii_case("S256")
    {
        warn!(
            endpoint = "authorize",
            status = 400,
            reason = "pkce_method_not_s256",
            "rejected non-S256 code_challenge_method"
        );
        return Err(Box::new(oauth_error(
            StatusCode::BAD_REQUEST,
            "invalid_request",
            "code_challenge_method must be S256",
        )));
    }
    Ok(code_challenge.to_owned())
}

pub async fn authorize(State(state): State<OAuthProxyState>, RawQuery(raw): RawQuery) -> Response {
    let cfg = &state.inner.cfg;
    let Some(client_id) = cfg.client_id.as_ref() else {
        return (
            StatusCode::SERVICE_UNAVAILABLE,
            "M365_MCP_CLIENT_ID is not set. Create the Entra app using the README click-path and restart.\n",
        )
            .into_response();
    };
    let pairs = parse_pairs(&raw.unwrap_or_default());
    let Some(client_redirect_uri) = pairs
        .iter()
        .find(|(key, _)| key == "redirect_uri")
        .map(|(_, value)| value.clone())
    else {
        warn!(
            endpoint = "authorize",
            "rejected request without redirect_uri"
        );
        return (StatusCode::BAD_REQUEST, "missing redirect_uri\n").into_response();
    };
    if !is_allowed_redirect_uri(&cfg.oauth_redirect_uris, &client_redirect_uri) {
        // Never the URI itself: it is whatever an unauthenticated caller sent.
        // The callback to allowlist comes from the client's documentation.
        warn!(
            endpoint = "authorize",
            status = 400,
            reason = "redirect_uri_not_allowlisted",
            "rejected redirect_uri"
        );
        return (StatusCode::BAD_REQUEST, "unregistered redirect_uri\n").into_response();
    }
    let code_challenge = match resource_and_pkce(cfg, &pairs) {
        Ok(code_challenge) => code_challenge,
        Err(response) => return *response,
    };
    let client_state = pairs
        .iter()
        .find(|(key, _)| key == "state")
        .map(|(_, value)| value.clone());
    let proxy_state = random_state();
    state.insert(
        proxy_state.clone(),
        Pending {
            client_redirect_uri,
            client_state,
            created: Instant::now(),
        },
    );

    let Ok(mut upstream) = Url::parse(&cfg.entra_authorize_url) else {
        return StatusCode::INTERNAL_SERVER_ERROR.into_response();
    };
    {
        let mut query = upstream.query_pairs_mut();
        query.append_pair("client_id", client_id);
        query.append_pair("response_type", "code");
        query.append_pair("redirect_uri", &cfg.callback_url);
        query.append_pair("response_mode", "query");
        query.append_pair("state", &proxy_state);
        query.append_pair("scope", &upstream_scope(cfg));
        let requested_prompt = pairs
            .iter()
            .find(|(key, _)| key == "prompt")
            .map(|(_, value)| value.as_str());
        query.append_pair(
            "prompt",
            requested_prompt
                .filter(|prompt| *prompt != "consent")
                .unwrap_or("select_account"),
        );
        query.append_pair("code_challenge", &code_challenge);
        query.append_pair("code_challenge_method", "S256");
        for key in ["login_hint", "domain_hint"] {
            if let Some(value) = pairs
                .iter()
                .find(|(candidate, _)| candidate == key)
                .map(|(_, value)| value)
            {
                query.append_pair(key, value);
            }
        }
    }
    Redirect::to(upstream.as_str()).into_response()
}

pub async fn callback(State(state): State<OAuthProxyState>, RawQuery(raw): RawQuery) -> Response {
    let pairs: HashMap<String, String> =
        parse_pairs(&raw.unwrap_or_default()).into_iter().collect();
    // Guest tenants share this callback, because the registration has exactly
    // one redirect URI: an administrator's consent lands here, and so does a
    // guest sign-in, recognised by a state only the guest service issued.
    // Neither ever redirects to an MCP client or mints anything for one.
    if let Some(guests) = &state.inner.guests {
        if pairs.contains_key("admin_consent")
            || pairs
                .get("state")
                .is_some_and(|value| value == "adminconsent")
        {
            return crate::guest::admin_consent_page(&pairs);
        }
        if pairs
            .get("state")
            .is_some_and(|value| guests.owns_state(value))
        {
            let (status, body) = guests.finish(&pairs).await;
            return (status, body).into_response();
        }
    }
    let Some(proxy_state) = pairs.get("state") else {
        return (StatusCode::BAD_REQUEST, "missing state\n").into_response();
    };
    let Some(pending) = state.take(proxy_state) else {
        warn!(endpoint = "callback", "rejected unknown or expired state");
        return (StatusCode::BAD_REQUEST, "unknown or expired state\n").into_response();
    };
    let Ok(mut destination) = Url::parse(&pending.client_redirect_uri) else {
        return (StatusCode::BAD_REQUEST, "bad client redirect_uri\n").into_response();
    };
    {
        let mut query = destination.query_pairs_mut();
        for key in ["code", "error", "error_description"] {
            if let Some(value) = pairs.get(key) {
                query.append_pair(key, value);
            }
        }
        if let Some(client_state) = pending.client_state {
            query.append_pair("state", &client_state);
        }
        // RFC 9207 mix-up defence: name the issuer on success and on error.
        query.append_pair("iss", &state.inner.cfg.resource_url);
    }
    Redirect::to(destination.as_str()).into_response()
}

/// Builds the Entra token request. The client's own redirect URI is checked
/// but never forwarded — Entra only ever sees our callback.
fn upstream_form(
    cfg: &Config,
    client_id: &str,
    incoming: &HashMap<String, String>,
) -> Result<Vec<(String, String)>, Box<Response>> {
    let grant_type = incoming.get("grant_type").map_or("", String::as_str);
    let mut form = vec![
        ("client_id".to_owned(), client_id.to_owned()),
        ("grant_type".to_owned(), grant_type.to_owned()),
    ];
    match grant_type {
        "authorization_code" => {
            let Some(redirect_uri) = incoming.get("redirect_uri") else {
                warn!(
                    endpoint = "token",
                    "rejected authorization_code without redirect_uri"
                );
                return Err(Box::new(
                    (StatusCode::BAD_REQUEST, "missing redirect_uri\n").into_response(),
                ));
            };
            if !is_allowed_redirect_uri(&cfg.oauth_redirect_uris, redirect_uri) {
                warn!(
                    endpoint = "token",
                    status = 400,
                    reason = "redirect_uri_not_allowlisted",
                    "rejected redirect_uri"
                );
                return Err(Box::new(
                    (StatusCode::BAD_REQUEST, "unregistered redirect_uri\n").into_response(),
                ));
            }
            if incoming.get("code_verifier").is_none_or(String::is_empty) {
                warn!(
                    endpoint = "token",
                    "rejected authorization_code without a PKCE code_verifier"
                );
                return Err(Box::new(oauth_error(
                    StatusCode::BAD_REQUEST,
                    "invalid_request",
                    "code_verifier is required; every code this server issues is PKCE-bound",
                )));
            }
            form.push(("redirect_uri".to_owned(), cfg.callback_url.clone()));
            for key in ["code", "code_verifier"] {
                if let Some(value) = incoming.get(key) {
                    form.push((key.to_owned(), value.clone()));
                }
            }
        }
        "refresh_token" => {
            if let Some(value) = incoming.get("refresh_token") {
                form.push(("refresh_token".to_owned(), value.clone()));
            }
            // **No `scope` here.** Without it Entra returns every scope already
            // granted. With it, one scope the tenant has not consented refuses
            // the refresh outright (AADSTS65001) and ends every live session.
            //
            // The **authorize redirect** keeps it, because that is where it
            // drives consent and has to name what we want. The
            // `authorization_code` exchange does not need
            // one: the code already carries the consent Entra recorded.
        }
        _ => {
            warn!(endpoint = "token", "rejected unsupported grant_type");
            return Err(Box::new(
                (
                    StatusCode::BAD_REQUEST,
                    axum::Json(serde_json::json!({"error": "unsupported_grant_type"})),
                )
                    .into_response(),
            ));
        }
    }
    Ok(form)
}

/// Pull the diagnosable half out of an Entra error body.
///
/// Returns the `error` code and the first `AADSTS…` token from
/// `error_description`, never the whole body: the description can run to
/// several lines carrying a correlation id and a timestamp, and a log line
/// that long is one nobody reads. Neither field is a secret; a failed exchange
/// returns no token at all.
fn upstream_error(bytes: &[u8]) -> (String, String) {
    let parsed: serde_json::Value =
        serde_json::from_slice(bytes).unwrap_or(serde_json::Value::Null);
    let code = parsed
        .get("error")
        .and_then(serde_json::Value::as_str)
        .unwrap_or("unparseable")
        .to_owned();
    let description = parsed
        .get("error_description")
        .and_then(serde_json::Value::as_str)
        .and_then(|text| {
            text.split_whitespace()
                .find(|word| word.starts_with("AADSTS"))
                .map(|word| word.trim_end_matches(':').to_owned())
        })
        .unwrap_or_else(|| "no AADSTS code".to_owned());
    (code, description)
}

pub async fn token(State(state): State<OAuthProxyState>, body: String) -> Response {
    let cfg = &state.inner.cfg;
    let Some(client_id) = cfg.client_id.as_ref() else {
        return (
            StatusCode::SERVICE_UNAVAILABLE,
            axum::Json(serde_json::json!({
                "error": "temporarily_unavailable",
                "error_description": "client_id not configured",
            })),
        )
            .into_response();
    };
    let incoming: HashMap<String, String> = parse_pairs(&body).into_iter().collect();
    if let Some(requested) = incoming.get("resource")
        && !resource_matches(cfg, requested)
    {
        warn!(
            endpoint = "token",
            status = 400,
            reason = "resource_mismatch",
            "rejected resource indicator"
        );
        return oauth_error(
            StatusCode::BAD_REQUEST,
            "invalid_target",
            "resource must be https://<this host>/mcp",
        );
    }
    let mut form = match upstream_form(cfg, client_id, &incoming) {
        Ok(form) => form,
        Err(response) => return *response,
    };
    if let Some(secret) = cfg.client_secret() {
        form.push(("client_secret".to_owned(), secret.to_owned()));
    }

    let encoded = url::form_urlencoded::Serializer::new(String::new())
        .extend_pairs(form)
        .finish();
    let relayed = async {
        let upstream = state
            .inner
            .http
            .post(&cfg.entra_token_url)
            .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded")
            .header(header::ACCEPT, "application/json")
            .body(encoded)
            .send()
            .await?;
        let status = upstream.status();
        let content_type = upstream
            .headers()
            .get(header::CONTENT_TYPE)
            .cloned()
            .unwrap_or_else(|| axum::http::HeaderValue::from_static("application/json"));
        Ok::<_, reqwest::Error>((status, content_type, upstream.bytes().await?))
    };
    match relayed.await {
        Ok((status, content_type, bytes)) => {
            // Entra names the cause, and the log is where a person looks for
            // it. `error` and `error_codes` are the machine-readable fields,
            // `AADSTS…` is what a person searches for, and none of the three
            // is a secret. The token, the code and the refresh token are never
            // logged.
            // A home refresh token this proxy relays is what a guest-tenant
            // call redeems later; kept in memory, never logged. Only a
            // success can carry one, and `capture` keeps it only for the home
            // tenant and an allowlisted subject.
            if status.is_success()
                && let Some(guests) = &state.inner.guests
            {
                guests.capture(&bytes);
            }
            if !status.is_success() {
                let (code, description) = upstream_error(&bytes);
                warn!(
                    endpoint = "token",
                    status = status.as_u16(),
                    upstream_error = code,
                    upstream_description = description,
                    grant_type = incoming.get("grant_type").map_or("-", String::as_str),
                    "token exchange refused by Entra"
                );
            }
            Response::builder()
                .status(status)
                .header(header::CONTENT_TYPE, content_type)
                .body(Body::from(bytes))
                .unwrap_or_else(|_| StatusCode::BAD_GATEWAY.into_response())
        }
        Err(error) => {
            warn!(error = %error, "token proxy upstream error");
            (StatusCode::BAD_GATEWAY, "token endpoint upstream error\n").into_response()
        }
    }
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {

    /// Captures the process's own log, so a test can assert it said something.
    #[derive(Clone, Default)]
    struct Captured(std::sync::Arc<std::sync::Mutex<Vec<u8>>>);

    impl std::io::Write for Captured {
        fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
            self.0.lock().unwrap().extend_from_slice(buf);
            Ok(buf.len())
        }
        fn flush(&mut self) -> std::io::Result<()> {
            Ok(())
        }
    }

    impl<'a> tracing_subscriber::fmt::MakeWriter<'a> for Captured {
        type Writer = Self;
        fn make_writer(&'a self) -> Self::Writer {
            self.clone()
        }
    }

    /// The call site, not the helper: a refusal must reach the log, not merely
    /// be formattable.
    #[tokio::test]
    async fn a_refused_exchange_reaches_the_log_and_not_only_the_client() {
        use axum::Router;
        let entra = Router::new().fallback(|| async {
            (
                StatusCode::BAD_REQUEST,
                axum::Json(serde_json::json!({
                    "error": "invalid_grant",
                    "error_description": "AADSTS65001: The user or administrator has not consented."
                })),
            )
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, entra).await;
        });

        let mut cfg = config(Some("entra-app-id"));
        cfg.entra_token_url = format!("http://{addr}/token");

        let captured = Captured::default();
        let subscriber = tracing_subscriber::fmt()
            .with_writer(captured.clone())
            .with_max_level(tracing::Level::WARN)
            .without_time()
            .finish();
        let guard = tracing::subscriber::set_default(subscriber);

        let response = token(
            State(OAuthProxyState::new(cfg)),
            "grant_type=refresh_token&refresh_token=whatever".to_owned(),
        )
        .await;
        drop(guard);

        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        let logged = String::from_utf8_lossy(&captured.0.lock().unwrap()).into_owned();
        assert!(
            logged.contains("token exchange refused by Entra"),
            "a refusal must leave a trace; log was: {logged:?}"
        );
        assert!(
            logged.contains("AADSTS65001") && logged.contains("invalid_grant"),
            "the trace must carry the code a person would search for; log was: {logged:?}"
        );
        assert!(
            logged.contains("refresh_token"),
            "and which grant it was, since a refresh failing is not a sign-in failing; \
             log was: {logged:?}"
        );
    }

    #[tokio::test]
    async fn a_token_response_that_breaks_off_is_a_502() {
        use tokio::io::{AsyncReadExt as _, AsyncWriteExt as _};
        let entra = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let mut cfg = config(Some("entra-app-id"));
        cfg.entra_token_url = format!("http://{}/token", entra.local_addr().unwrap());
        tokio::spawn(async move {
            let (mut socket, _) = entra.accept().await.unwrap();
            let _ = socket.read(&mut [0; 4096]).await.unwrap();
            socket
                .write_all(b"HTTP/1.1 200 OK\r\ncontent-length: 100\r\n\r\n{")
                .await
                .unwrap();
        });
        let response = token(
            State(OAuthProxyState::new(cfg)),
            "grant_type=refresh_token&refresh_token=whatever".to_owned(),
        )
        .await;
        assert_eq!(response.status(), StatusCode::BAD_GATEWAY);
    }

    /// The log line for a failed exchange carries Entra's error code and the
    /// AADSTS number.
    #[test]
    fn an_entra_refusal_yields_the_code_a_person_would_search_for() {
        let body = br#"{"error":"invalid_grant","error_description":"AADSTS65001: The user or administrator has not consented to use the application.\r\nTrace ID: abc\r\nCorrelation ID: def\r\nTimestamp: 2026-08-29"}"#;
        let (code, aadsts) = upstream_error(body);
        assert_eq!(code, "invalid_grant");
        assert_eq!(aadsts, "AADSTS65001", "the trailing colon must be trimmed");
    }

    #[test]
    fn an_unreadable_entra_body_still_logs_something_rather_than_nothing() {
        // The failure mode to avoid is a log line that says nothing at all
        // because the body was not JSON, which is how this got lost the first
        // time.
        let (code, aadsts) = upstream_error(b"<html>gateway timeout</html>");
        assert_eq!(code, "unparseable");
        assert_eq!(aadsts, "no AADSTS code");

        let (code, aadsts) = upstream_error(br#"{"error":"invalid_request"}"#);
        assert_eq!(code, "invalid_request");
        assert_eq!(aadsts, "no AADSTS code");
    }

    /// The refresh form must carry no `scope`, because a scope the
    /// tenant has not consented makes Entra refuse the refresh outright, and a
    /// release adding one to `GRAPH_SCOPES` therefore breaks every live session
    /// until somebody clicks consent.
    ///
    /// Asserted on `upstream_form`, which is the value `token` sends, and again
    /// below against a stub Entra that records what actually arrived.
    #[test]
    fn the_refresh_form_carries_no_scope() {
        let cfg = config(Some("entra-app-id"));
        let incoming = HashMap::from([
            ("grant_type".to_owned(), "refresh_token".to_owned()),
            ("refresh_token".to_owned(), "whatever".to_owned()),
        ]);
        let form = upstream_form(&cfg, "entra-app-id", &incoming).unwrap();

        assert!(
            !form.iter().any(|(key, _)| key == "scope"),
            "the refresh form must send no scope: {form:?}"
        );
        assert!(
            form.iter().any(|(key, _)| key == "refresh_token"),
            "and must still send the token itself: {form:?}"
        );
    }

    /// The authorize redirect is the only leg that carries the scopes that
    /// drive consent, so narrowing the refresh must not narrow it too.
    #[tokio::test]
    async fn the_authorize_redirect_still_carries_every_scope() {
        let response = authorize_query(
            "response_type=code&client_id=c&redirect_uri=https://claude.ai/api/mcp/auth_callback\
             &code_challenge=E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM\
             &code_challenge_method=S256&state=s"
                .to_owned(),
        )
        .await;

        let location = response
            .headers()
            .get(axum::http::header::LOCATION)
            .and_then(|value| value.to_str().ok())
            .unwrap_or_default()
            .to_owned();
        let url = Url::parse(&location).unwrap();
        let scope = url
            .query_pairs()
            .find(|(key, _)| key == "scope")
            .map(|(_, value)| value.into_owned())
            .unwrap_or_default();

        assert_eq!(
            scope,
            upstream_scope(&config(Some("c"))),
            "location was {location}"
        );
    }

    /// And the exchange carries none.
    #[test]
    fn the_authorization_code_form_carries_no_scope_either() {
        let cfg = config(Some("entra-app-id"));
        let incoming = HashMap::from([
            ("grant_type".to_owned(), "authorization_code".to_owned()),
            ("code".to_owned(), "abc".to_owned()),
            ("code_verifier".to_owned(), "v".to_owned()),
            (
                "redirect_uri".to_owned(),
                "https://claude.ai/api/mcp/auth_callback".to_owned(),
            ),
        ]);
        let form = upstream_form(&cfg, "entra-app-id", &incoming).unwrap();
        assert!(!form.iter().any(|(key, _)| key == "scope"), "{form:?}");
    }

    /// What `upstream_form` returns is only the answer if `token` sends it. A
    /// stub Entra records the body that arrived, which is the one reading no
    /// call-site change can pass behind.
    #[tokio::test]
    async fn the_body_entra_receives_on_a_refresh_has_no_scope() {
        use axum::Router;
        use std::sync::{Arc, Mutex};

        let seen: Arc<Mutex<String>> = Arc::default();
        let recorder = Arc::clone(&seen);
        let entra = Router::new().fallback(move |body: String| {
            let recorder = Arc::clone(&recorder);
            async move {
                *recorder.lock().unwrap() = body;
                axum::Json(serde_json::json!({"access_token": "t", "token_type": "Bearer"}))
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, entra).await;
        });

        let mut cfg = config(Some("entra-app-id"));
        cfg.entra_token_url = format!("http://{addr}/token");
        let response = token(
            State(OAuthProxyState::new(cfg)),
            "grant_type=refresh_token&refresh_token=whatever".to_owned(),
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);

        let body = seen.lock().unwrap().clone();
        assert!(
            body.contains("refresh_token=whatever"),
            "the stub must have received the exchange at all: {body:?}"
        );
        assert!(
            !body.contains("scope="),
            "a scope reached Entra on a refresh: {body:?}"
        );
    }

    /// Everything this server asks Entra for must be something its discovery
    /// documents say it supports.
    #[test]
    fn every_scope_sent_to_entra_is_one_this_server_advertises() {
        let owner = config(Some("c"));
        let mut delegate = config(Some("c"));
        let lena = vec!["lena.example@example.net".to_owned()];
        delegate.delegate =
            Some(crate::config::Delegate::new("jordan.example@example.net", &lena, &lena).unwrap());
        for cfg in [&owner, &delegate] {
            for scope in upstream_scope(cfg).split_whitespace() {
                assert!(
                    cfg.advertised_scopes().contains(&scope),
                    "{scope} is sent to Entra on every authorization and is not \
                 advertised, so the discovery documents deny a scope this \
                 server requires"
                );
            }
        }
        // The shared endpoint asks for the owner's set **and** the delegate's:
        // The principal keeps every read he has, the delegate gets the `.Shared` paths.
        let sent = upstream_scope(&delegate);
        let sent: Vec<&str> = sent.split_whitespace().collect();
        for scope in crate::config::GRAPH_SCOPES.iter().chain(
            [
                "Mail.Send.Shared",
                "Mail.ReadWrite.Shared",
                "Calendars.ReadWrite.Shared",
            ]
            .iter(),
        ) {
            assert!(sent.contains(scope), "{scope} not requested: {sent:?}");
        }
    }

    /// The other direction is deliberately not asserted. `openid` and the Graph
    /// permissions are both sent and advertised today, but advertising a scope
    /// a client may legitimately ask for and this proxy does not forward is a
    /// different question from advertising less than it uses, and only the
    /// second is a contradiction.
    #[test]
    fn offline_access_is_both_sent_and_advertised() {
        let cfg = config(Some("c"));
        assert!(
            upstream_scope(&cfg)
                .split_whitespace()
                .any(|s| s == "offline_access")
        );
        assert!(cfg.advertised_scopes().contains(&"offline_access"));
    }

    use std::net::SocketAddr;

    use axum::http::header;

    use super::*;

    fn config(client_id: Option<&str>) -> Config {
        Config::new(
            "https://m365-mcp.example.net",
            "example.net",
            SocketAddr::from(([0, 0, 0, 0], 3000)),
        )
        .unwrap()
        .with_client_id(client_id)
    }

    #[tokio::test]
    async fn missing_client_id_makes_authorize_unavailable() {
        let response = authorize(
            State(OAuthProxyState::new(config(None))),
            RawQuery(Some(
                "redirect_uri=cursor%3A%2F%2Fanysphere.cursor-mcp%2Foauth%2Fcallback".to_owned(),
            )),
        )
        .await;
        assert_eq!(response.status(), StatusCode::SERVICE_UNAVAILABLE);
    }

    const CURSOR_REDIRECT: &str =
        "redirect_uri=cursor%3A%2F%2Fanysphere.cursor-mcp%2Foauth%2Fcallback";

    async fn authorize_query(query: String) -> Response {
        authorize(
            State(OAuthProxyState::new(config(Some("entra-app-id")))),
            RawQuery(Some(query)),
        )
        .await
    }

    #[tokio::test]
    async fn authorize_refuses_clients_without_pkce() {
        let response = authorize_query(format!("response_type=code&{CURSOR_REDIRECT}")).await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);

        let plain = authorize_query(format!(
            "response_type=code&{CURSOR_REDIRECT}&code_challenge=abc&code_challenge_method=plain"
        ))
        .await;
        assert_eq!(plain.status(), StatusCode::BAD_REQUEST);
    }

    #[tokio::test]
    async fn authorize_accepts_our_resource_and_rejects_another() {
        let ours = authorize_query(format!(
            "{CURSOR_REDIRECT}&code_challenge=abc&resource=https%3A%2F%2Fm365-mcp.example.net%2Fmcp"
        ))
        .await;
        assert_eq!(ours.status(), StatusCode::SEE_OTHER);

        let theirs = authorize_query(format!(
            "{CURSOR_REDIRECT}&code_challenge=abc&resource=https%3A%2F%2Fjmap-mcp.example.net%2Fmcp"
        ))
        .await;
        assert_eq!(theirs.status(), StatusCode::BAD_REQUEST);
    }

    #[tokio::test]
    async fn callback_names_the_issuer_to_the_client() {
        let state = OAuthProxyState::new(config(Some("entra-app-id")));
        let authorized = authorize(
            State(state.clone()),
            RawQuery(Some(format!(
                "{CURSOR_REDIRECT}&code_challenge=abc&state=client-state"
            ))),
        )
        .await;
        let location = authorized
            .headers()
            .get(header::LOCATION)
            .unwrap()
            .to_str()
            .unwrap()
            .to_owned();
        let proxy_state = Url::parse(&location)
            .unwrap()
            .query_pairs()
            .find(|(key, _)| key == "state")
            .map(|(_, value)| value.into_owned())
            .unwrap();

        let response = callback(
            State(state),
            RawQuery(Some(format!("code=auth-code&state={proxy_state}"))),
        )
        .await;
        assert_eq!(response.status(), StatusCode::SEE_OTHER);
        let back = response
            .headers()
            .get(header::LOCATION)
            .unwrap()
            .to_str()
            .unwrap();
        let back = Url::parse(back).unwrap();
        let param = |key: &str| {
            back.query_pairs()
                .find(|(candidate, _)| candidate == key)
                .map(|(_, value)| value.into_owned())
        };
        assert_eq!(back.scheme(), "cursor");
        assert_eq!(param("code").as_deref(), Some("auth-code"));
        assert_eq!(param("state").as_deref(), Some("client-state"));
        assert_eq!(
            param("iss").as_deref(),
            Some("https://m365-mcp.example.net")
        );
    }

    #[tokio::test]
    async fn token_requires_the_pkce_verifier() {
        let response = token(
            State(OAuthProxyState::new(config(Some("entra-app-id")))),
            format!("grant_type=authorization_code&code=abc&{CURSOR_REDIRECT}"),
        )
        .await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
    }

    #[tokio::test]
    async fn entra_only_sees_our_callback() {
        let response = authorize(
            State(OAuthProxyState::new(config(Some("entra-app-id")))),
            RawQuery(Some(
                "response_type=code&redirect_uri=cursor%3A%2F%2Fanysphere.cursor-mcp%2Foauth%2Fcallback&code_challenge=abc&code_challenge_method=S256"
                    .to_owned(),
            )),
        )
        .await;
        assert_eq!(response.status(), StatusCode::SEE_OTHER);
        let location = response
            .headers()
            .get(header::LOCATION)
            .unwrap()
            .to_str()
            .unwrap();
        let upstream = Url::parse(location).unwrap();
        assert_eq!(upstream.path(), "/example.net/oauth2/v2.0/authorize");
        assert_eq!(
            upstream
                .query_pairs()
                .find(|(key, _)| key == "redirect_uri")
                .map(|(_, value)| value.into_owned()),
            Some("https://m365-mcp.example.net/oauth/callback".to_owned())
        );
    }
}
