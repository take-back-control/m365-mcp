//! RFC 9728 protected-resource metadata, RFC 8414 authorization-server
//! metadata, and the RFC 7591 static-client DCR shim.

use axum::Json;
use axum::extract::State;
use axum::http::{StatusCode, header};
use axum::response::{IntoResponse, Response};
use serde::Serialize;
use serde_json::{Value, json};

use crate::config::{Config, SERVER_NAME};
use crate::oauth_redirect::is_allowed_redirect_uri;

#[derive(Debug, Serialize)]
pub struct ProtectedResourceMetadata {
    pub resource: String,
    pub authorization_servers: Vec<String>,
    pub bearer_methods_supported: Vec<&'static str>,
    pub scopes_supported: Vec<&'static str>,
}

impl ProtectedResourceMetadata {
    pub fn from_config(cfg: &Config) -> Self {
        Self {
            resource: cfg.mcp_resource.clone(),
            authorization_servers: vec![cfg.resource_url.clone()],
            bearer_methods_supported: vec!["header"],
            scopes_supported: cfg.advertised_scopes().to_vec(),
        }
    }
}

#[derive(Debug, Serialize)]
pub struct AuthorizationServerMetadata {
    pub issuer: String,
    pub authorization_endpoint: String,
    pub token_endpoint: String,
    /// Entra's tenant JWKS. RFC 8414 makes this optional, but this document is
    /// also served at `/.well-known/openid-configuration`, and OIDC Discovery
    /// makes it REQUIRED — a client that fetches the OIDC path and validates
    /// the schema discards the whole document without it, then has no
    /// authorization server to talk to.
    pub jwks_uri: String,
    pub userinfo_endpoint: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub registration_endpoint: Option<String>,
    pub response_types_supported: Vec<&'static str>,
    pub response_modes_supported: Vec<&'static str>,
    pub grant_types_supported: Vec<&'static str>,
    pub code_challenge_methods_supported: Vec<&'static str>,
    pub token_endpoint_auth_methods_supported: Vec<&'static str>,
    pub scopes_supported: Vec<&'static str>,
    /// RFC 9207. The callback always echoes `iss`, including on error.
    pub authorization_response_iss_parameter_supported: bool,
}

impl AuthorizationServerMetadata {
    pub fn from_config(cfg: &Config) -> Self {
        Self {
            issuer: cfg.resource_url.clone(),
            authorization_endpoint: format!("{}/authorize", cfg.resource_url),
            token_endpoint: format!("{}/token", cfg.resource_url),
            jwks_uri: cfg.entra_jwks_uri.clone(),
            userinfo_endpoint: cfg.userinfo_endpoint.clone(),
            registration_endpoint: cfg
                .dcr_client_id
                .as_ref()
                .map(|_| format!("{}/register", cfg.resource_url)),
            response_types_supported: vec!["code"],
            response_modes_supported: vec!["query"],
            grant_types_supported: vec!["authorization_code", "refresh_token"],
            code_challenge_methods_supported: vec!["S256"],
            token_endpoint_auth_methods_supported: if cfg.client_secret().is_some() {
                vec!["client_secret_post", "none"]
            } else {
                vec!["none"]
            },
            scopes_supported: cfg.advertised_scopes().to_vec(),
            authorization_response_iss_parameter_supported: true,
        }
    }
}

pub async fn protected_resource_metadata(State(cfg): State<Config>) -> Response {
    json_no_store(ProtectedResourceMetadata::from_config(&cfg))
}

pub async fn authorization_server_metadata(State(cfg): State<Config>) -> Response {
    json_no_store(AuthorizationServerMetadata::from_config(&cfg))
}

pub async fn register(State(cfg): State<Config>, body: Option<Json<Value>>) -> Response {
    // A JSON error object even when registration is off, as RFC 7591 §3.2.2
    // has every registration error: a client that gets plain text shows a
    // generic failure instead of the reason.
    let Some(client_id) = cfg.dcr_client_id.as_ref() else {
        return json_status(
            StatusCode::NOT_FOUND,
            json!({
                "error": "registration_not_supported",
                "error_description": "dynamic client registration is not configured on this server",
            }),
        );
    };

    let field = body
        .as_ref()
        .and_then(|Json(value)| value.get("redirect_uris"));
    let requested = field
        .and_then(Value::as_array)
        .map(|values| {
            values
                .iter()
                .filter_map(Value::as_str)
                .map(str::to_owned)
                .collect::<Vec<_>>()
        })
        .unwrap_or_default();
    let rejected = requested
        .iter()
        .filter(|uri| !is_allowed_redirect_uri(&cfg.oauth_redirect_uris, uri))
        .cloned()
        .collect::<Vec<_>>();
    if !rejected.is_empty() {
        // A count, not the URIs: they are whatever an unauthenticated caller
        // sent. The callback to allowlist comes from the client's documentation.
        tracing::warn!(
            endpoint = "register",
            status = 400,
            reason = "redirect_uri_not_allowlisted",
            rejected = rejected.len(),
            "rejected redirect_uri"
        );
        return json_status(
            StatusCode::BAD_REQUEST,
            json!({
                "error": "invalid_redirect_uri",
                "error_description": format!("redirect_uri not allowlisted: {}", rejected.join(", ")),
            }),
        );
    }
    // A registration with no usable `redirect_uris` is malformed under RFC 7591
    // §2 for a redirect-based flow, and §3.2.2 answers it with 400
    // `invalid_redirect_uri`. The log line says which shape arrived.
    if requested.is_empty() {
        tracing::warn!(
            endpoint = "register",
            status = 400,
            reason = "no_redirect_uri",
            redirect_uris = redirect_uris_shape(field),
            "rejected registration without a usable redirect_uri"
        );
        return json_status(
            StatusCode::BAD_REQUEST,
            json!({
                "error": "invalid_redirect_uri",
                "error_description": "redirect_uris must list at least one redirect URI",
            }),
        );
    }
    let granted = requested;
    let client_name = body
        .as_ref()
        .and_then(|Json(value)| value.get("client_name"))
        .and_then(Value::as_str)
        .unwrap_or(SERVER_NAME);
    json_status(
        StatusCode::CREATED,
        json!({
            "client_id": client_id,
            "client_name": client_name,
            "token_endpoint_auth_method": "none",
            "grant_types": ["authorization_code", "refresh_token"],
            "response_types": ["code"],
            "redirect_uris": granted,
            "scope": cfg.advertised_scopes().join(" "),
            "client_id_issued_at": now_unix(),
            // No `client_secret_expires_at`. RFC 7591 makes it REQUIRED only
            // when a client_secret is issued, and this server never issues one
            // — it hands back a pre-provisioned public PKCE client. Sending it
            // anyway advertises a confidential client, and a client that
            // believes it holds a secret authenticates at /token with
            // client_secret_post instead of `none` and is rejected.
        }),
    )
}

/// How `redirect_uris` arrived, for the log line only. The four cases collapse
/// to the same empty `Vec`, and they are four different client bugs: the field
/// missing, an explicitly empty array, something that is not an array, and an
/// array whose entries are not strings and were dropped in parsing.
///
/// Every label is true of the argument alone. The fifth arm exists because the
/// alternative was a label asserting "no strings" about an array this
/// function never inspected, which is accurate only while the sole caller keeps
/// checking that first. If `array with string entries` ever appears beside the
/// warning that calls this, the caller and this function have come apart.
///
/// The label says `string entries`, not `usable` ones: it checks `is_string`
/// and nothing else, so `[""]` is a string entry. Calling it usable would be
/// the same lie one arm up, asserting a property this function never tests.
fn redirect_uris_shape(field: Option<&Value>) -> &'static str {
    match field {
        None => "absent",
        Some(Value::Array(values)) if values.is_empty() => "empty array",
        Some(Value::Array(values)) if values.iter().any(Value::is_string) => {
            "array with string entries"
        }
        Some(Value::Array(_)) => "array with no string entries",
        Some(_) => "not an array",
    }
}

/// RFC 6750 challenge carrying the RFC 9728 discovery pointer and the scopes
/// this resource needs. `error` is `Some("invalid_token")` only when a
/// credential was presented and rejected; an absent credential gets the bare
/// discovery challenge.
pub fn www_authenticate_header(resource_url: &str, scopes: &[&str], error: Option<&str>) -> String {
    let mut parts = vec![format!(
        r#"resource_metadata="{}/.well-known/oauth-protected-resource/mcp""#,
        resource_url.trim_end_matches('/')
    )];
    if let Some(error) = error {
        parts.push(format!(r#"error="{error}""#));
    }
    parts.push(format!(r#"scope="{}""#, scopes.join(" ")));
    format!("Bearer {}", parts.join(", "))
}

fn json_no_store<T: Serialize>(value: T) -> Response {
    let mut response = Json(value).into_response();
    response.headers_mut().insert(
        header::CACHE_CONTROL,
        axum::http::HeaderValue::from_static("no-store"),
    );
    response
}

fn json_status(status: StatusCode, value: Value) -> Response {
    let mut response = (status, Json(value)).into_response();
    response.headers_mut().insert(
        header::CACHE_CONTROL,
        axum::http::HeaderValue::from_static("no-store"),
    );
    response
}

fn now_unix() -> i64 {
    i64::try_from(
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map_or(0, |duration| duration.as_secs()),
    )
    .unwrap_or(i64::MAX)
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {
    use std::net::SocketAddr;

    use axum::response::IntoResponse;

    use super::*;

    #[test]
    fn the_four_ways_a_registration_arrives_without_a_usable_redirect_uri() {
        // All four produce the same empty Vec and the same 201, so the log
        // line is the only thing that can tell them apart afterwards.
        let cases = [
            (None, "absent"),
            (Some(json!([])), "empty array"),
            (Some(json!([1, 2])), "array with no string entries"),
            (Some(json!("cursor://x")), "not an array"),
        ];
        for (field, expected) in cases {
            assert_eq!(
                redirect_uris_shape(field.as_ref()),
                expected,
                "{field:?} must not be reported as {expected:?}'s neighbour"
            );
        }
    }

    #[test]
    fn a_registration_that_did_supply_one_gets_its_own_label() {
        // The negative control. This input never reaches the warning, and the
        // point of giving it a distinct label is that if it ever does, the log
        // says so rather than claiming the array held nothing usable.
        let field = json!(["http://localhost:41234/callback"]);
        assert_eq!(
            redirect_uris_shape(Some(&field)),
            "array with string entries"
        );
        assert_ne!(
            redirect_uris_shape(Some(&field)),
            redirect_uris_shape(Some(&json!([1, 2]))),
            "a usable array and an unusable one must not share a label"
        );
    }

    fn config(client_id: Option<&str>) -> Config {
        Config::new(
            "https://m365-mcp.example.net",
            "example.net",
            SocketAddr::from(([0, 0, 0, 0], 3000)),
        )
        .unwrap()
        .with_client_id(client_id)
    }

    #[test]
    fn rfc_9728_resource_is_origin_plus_mcp() {
        let metadata = ProtectedResourceMetadata::from_config(&config(None));
        assert_eq!(metadata.resource, "https://m365-mcp.example.net/mcp");
        assert_eq!(
            metadata.authorization_servers,
            vec!["https://m365-mcp.example.net"]
        );
    }

    #[test]
    fn challenge_points_at_path_inserted_metadata_and_names_scopes() {
        assert_eq!(
            www_authenticate_header(
                "https://m365-mcp.example.net",
                crate::config::GRAPH_SCOPES,
                None
            ),
            r#"Bearer resource_metadata="https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp", scope="User.Read Mail.Read Calendars.Read Chat.Read Team.ReadBasic.All Channel.ReadBasic.All""#
        );
    }

    #[test]
    fn rejected_credentials_are_labelled_invalid_token() {
        let challenge = www_authenticate_header(
            "https://m365-mcp.example.net",
            crate::config::GRAPH_SCOPES,
            Some("invalid_token"),
        );
        assert!(
            challenge.contains(r#"error="invalid_token""#),
            "{challenge}"
        );
        assert!(
            challenge.contains(
                r#"resource_metadata="https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp""#
            ),
            "{challenge}"
        );
    }

    #[test]
    fn authorization_server_metadata_advertises_rfc_9207() {
        let metadata = AuthorizationServerMetadata::from_config(&config(Some("entra-app-id")));
        assert!(metadata.authorization_response_iss_parameter_supported);
        assert_eq!(metadata.code_challenge_methods_supported, vec!["S256"]);
    }

    #[tokio::test]
    async fn dcr_accepts_compiled_set_and_rejects_attacker() {
        let cfg = config(Some("entra-app-id"));
        let accepted = register(
            State(cfg.clone()),
            Some(Json(json!({
                "redirect_uris": [
                    "cursor://anysphere.cursor-mcp/oauth/callback",
                    "grokbot://mcp/oauth/callback",
                    "http://localhost:8787/callback",
                    "https://www.cursor.com/agents/mcp/oauth/callback"
                ]
            }))),
        )
        .await
        .into_response();
        assert_eq!(accepted.status(), StatusCode::CREATED);

        let rejected = register(
            State(cfg),
            Some(Json(json!({
                "redirect_uris": ["https://attacker.example/callback"]
            }))),
        )
        .await
        .into_response();
        assert_eq!(rejected.status(), StatusCode::BAD_REQUEST);
    }

    async fn body_of(response: Response) -> Value {
        let body = axum::body::to_bytes(response.into_body(), 64 * 1024)
            .await
            .unwrap();
        serde_json::from_slice(&body).unwrap()
    }

    /// RFC 7591 §2: a redirect-based client must name its redirect URIs, and
    /// §3.2.2 refuses one that does not with `invalid_redirect_uri`. Every
    /// shape of "none" is a 400 JSON error, never a 201 carrying the whole
    /// allowlist.
    #[tokio::test]
    async fn a_registration_without_a_redirect_uri_is_refused_as_rfc_7591_says() {
        for body in [
            None,
            Some(json!({})),
            Some(json!({"redirect_uris": []})),
            Some(json!({"redirect_uris": "https://claude.ai/api/mcp/auth_callback"})),
            Some(json!({"redirect_uris": [42]})),
        ] {
            let response = register(State(config(Some("entra-app-id"))), body.clone().map(Json))
                .await
                .into_response();
            assert_eq!(response.status(), StatusCode::BAD_REQUEST, "{body:?}");
            let error = body_of(response).await;
            assert_eq!(error["error"], "invalid_redirect_uri", "{body:?}");
            assert!(error.get("redirect_uris").is_none(), "{error}");
        }
    }

    /// With registration off, `/register` still answers a JSON error object.
    #[tokio::test]
    async fn register_without_dcr_is_a_json_404() {
        let mut cfg = config(Some("entra-app-id"));
        cfg.dcr_client_id = None;
        let response = register(
            State(cfg),
            Some(Json(json!({
                "redirect_uris": ["https://claude.ai/api/mcp/auth_callback"]
            }))),
        )
        .await
        .into_response();
        assert_eq!(response.status(), StatusCode::NOT_FOUND);
        assert_eq!(
            body_of(response).await["error"],
            "registration_not_supported"
        );
    }

    /// The hosted `ChatGPT` connector callback registers with no configuration,
    /// like the Claude callbacks.
    #[tokio::test]
    async fn the_chatgpt_connector_callback_is_compiled_in() {
        let response = register(
            State(config(Some("entra-app-id"))),
            Some(Json(json!({
                "redirect_uris": ["https://chatgpt.com/connector_platform_oauth_redirect"]
            }))),
        )
        .await
        .into_response();
        assert_eq!(response.status(), StatusCode::CREATED);
    }

    /// A public client is issued no secret, so RFC 7591's
    /// `client_secret_expires_at` must be absent. Sending it advertises a
    /// confidential client; a client that believes it holds a secret
    /// authenticates at `/token` with `client_secret_post` rather than the
    /// `none` this server accepts, and the connection fails at the token
    /// exchange with nothing in the logs to say why.
    #[tokio::test]
    async fn dcr_never_claims_a_client_secret() {
        let response = register(
            State(config(Some("entra-app-id"))),
            Some(Json(json!({
                "redirect_uris": ["grokbot://mcp/oauth/callback"]
            }))),
        )
        .await
        .into_response();
        assert_eq!(response.status(), StatusCode::CREATED);
        let body = axum::body::to_bytes(response.into_body(), 64 * 1024)
            .await
            .unwrap();
        let body: Value = serde_json::from_slice(&body).unwrap();
        assert_eq!(body["token_endpoint_auth_method"], "none");
        assert!(
            body.get("client_secret_expires_at").is_none(),
            "public client must not advertise a secret lifetime: {body}"
        );
        assert!(body.get("client_secret").is_none(), "{body}");
    }

    /// The same document is served at `/.well-known/openid-configuration`,
    /// where OIDC Discovery makes `jwks_uri` REQUIRED. A client that fetches
    /// that path and validates the schema discards the whole document without
    /// it, and is then left with no authorization server to talk to.
    #[test]
    fn authorization_server_metadata_is_a_valid_oidc_document() {
        let metadata = AuthorizationServerMetadata::from_config(&config(Some("entra-app-id")));
        assert_eq!(
            metadata.jwks_uri,
            "https://login.microsoftonline.com/example.net/discovery/v2.0/keys"
        );
        assert_eq!(
            metadata.userinfo_endpoint,
            "https://graph.microsoft.com/oidc/userinfo"
        );
    }
}
