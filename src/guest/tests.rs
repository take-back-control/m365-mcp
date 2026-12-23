//! Guest tenants: configuration, the refresh-token capture, redemption at the
//! guest authority, the interactive fallback, and the `tenant` argument
//! through the MCP transport, against one stub that plays both Entra and
//! Graph and records what it was asked.

use std::collections::HashMap;
use std::net::SocketAddr;
use std::sync::{Arc, Mutex};

use axum::Router;
use axum::extract::State;
use axum::http::{HeaderMap, Method, StatusCode, Uri};
use base64::Engine;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use serde_json::{Value, json};

use super::*;
use crate::config::{Config, Families, GuestTenant, parse_guest_tenants};
use crate::cursor::CursorStore;
use crate::graph::GraphClient;
use crate::mcp::M365McpService;

const HOME: &str = "00000001-0000-4000-8000-000000000001";
const FABRIKAM: &str = "00000003-0000-4000-8000-000000000003";
const TAILSPIN: &str = "00000004-0000-4000-8000-000000000004";
const CLIENT: &str = "00000000-0000-4000-8000-000000000001";
const JORDAN: &str = "jordan.example@example.net";
const LENA: &str = "lena.example@example.net";
/// The harness signs in as `sub-<username>` in tenant `tenant`.
const HARNESS_TENANT: &str = "tenant";
const HOME_RT: &str = "home-refresh-token-0123456789";

#[derive(Clone, Debug)]
struct Seen {
    #[allow(dead_code)]
    method: String,
    target: String,
    authorization: Option<String>,
    body: String,
}

impl Seen {
    fn form(&self) -> HashMap<String, String> {
        url::form_urlencoded::parse(self.body.as_bytes())
            .into_owned()
            .collect()
    }
}

type Responder = Arc<dyn Fn(&Seen) -> (u16, Value) + Send + Sync>;

struct Stub {
    base: String,
    seen: Arc<Mutex<Vec<Seen>>>,
}

impl Stub {
    fn seen(&self) -> Vec<Seen> {
        self.seen.lock().unwrap().clone()
    }
    fn token_requests(&self) -> Vec<Seen> {
        self.seen()
            .into_iter()
            .filter(|seen| seen.target.contains("/oauth2/v2.0/token"))
            .collect()
    }
    fn graph_requests(&self) -> Vec<Seen> {
        self.seen()
            .into_iter()
            .filter(|seen| seen.target.starts_with("/v1.0/"))
            .collect()
    }
}

async fn stub(responder: Responder) -> Stub {
    let seen = Arc::new(Mutex::new(Vec::new()));
    let state = (seen.clone(), responder);
    let app = Router::new()
        .fallback(
            |State((seen, responder)): State<(Arc<Mutex<Vec<Seen>>>, Responder)>,
             method: Method,
             uri: Uri,
             headers: HeaderMap,
             body: String| async move {
                let request = Seen {
                    method: method.to_string(),
                    target: uri.to_string(),
                    authorization: headers
                        .get("authorization")
                        .and_then(|value| value.to_str().ok())
                        .map(str::to_owned),
                    body,
                };
                let (status, answer) = responder(&request);
                seen.lock().unwrap().push(request);
                (
                    StatusCode::from_u16(status).unwrap(),
                    [(axum::http::header::CONTENT_TYPE, "application/json")],
                    answer.to_string(),
                )
            },
        )
        .with_state(state);
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let addr = listener.local_addr().unwrap();
    tokio::spawn(async move {
        let _ = axum::serve(listener, app).await;
    });
    Stub {
        base: format!("http://{addr}"),
        seen,
    }
}

/// An unsigned JWT carrying `claims`; this module reads claims only from
/// tokens Entra handed it, so the signature is never looked at.
fn jwt(claims: &Value) -> String {
    let header = URL_SAFE_NO_PAD.encode(br#"{"alg":"RS256","typ":"JWT"}"#);
    let payload = URL_SAFE_NO_PAD.encode(claims.to_string());
    format!("{header}.{payload}.c2ln")
}

fn graph_token(tid: &str, sub: &str) -> String {
    jwt(&json!({
        "aud": "https://graph.microsoft.com",
        "tid": tid,
        "sub": sub,
        "appid": CLIENT,
    }))
}

/// Entra answering a refresh at `tid` with a token for `answer_tid`.
fn redeemed(answer_tid: &str, access_sub: &str, refresh: &str) -> Value {
    json!({
        "token_type": "Bearer",
        "expires_in": 3599,
        "access_token": graph_token(answer_tid, access_sub),
        "refresh_token": refresh,
    })
}

fn config(stub_base: &str, allowed: &[&str], families: Families) -> Config {
    let mut cfg = Config::new(
        "https://m365-mcp.example",
        HOME,
        "127.0.0.1:0".parse::<SocketAddr>().unwrap(),
    )
    .unwrap();
    cfg.client_id = Some(CLIENT.to_owned());
    cfg.entra_token_url = format!("{stub_base}/{HOME}/oauth2/v2.0/token");
    cfg.allowed_subjects = allowed
        .iter()
        .map(|subject| (*subject).to_owned())
        .collect();
    cfg.families = families;
    cfg.guest_tenants =
        parse_guest_tenants(&format!("fabrikam={FABRIKAM},tailspin={TAILSPIN}"), HOME).unwrap();
    cfg
}

fn guests(stub_base: &str) -> GuestTokens {
    GuestTokens::new(&config(stub_base, &[JORDAN, LENA], Families::NONE)).unwrap()
}

fn fabrikam() -> GuestTenant {
    GuestTenant {
        alias: "fabrikam".to_owned(),
        id: FABRIKAM.to_owned(),
    }
}

/// The subject key of a harness session signed in as `username`.
fn harness_key(username: &str) -> String {
    subject_key(HARNESS_TENANT, &format!("sub-{username}"))
}

// ---- configuration -------------------------------------------------------

#[test]
fn guest_tenants_parse_and_every_malformed_entry_refuses_to_boot() {
    let parsed = parse_guest_tenants(
        &format!(
            " fabrikam = {}, tailspin={TAILSPIN} ,",
            FABRIKAM.to_uppercase()
        ),
        HOME,
    )
    .unwrap();
    assert_eq!(
        parsed,
        vec![
            GuestTenant {
                alias: "fabrikam".to_owned(),
                id: FABRIKAM.to_owned()
            },
            GuestTenant {
                alias: "tailspin".to_owned(),
                id: TAILSPIN.to_owned()
            },
        ]
    );
    assert!(parse_guest_tenants("", HOME).unwrap().is_empty());
    for bad in [
        format!("fabrikam{FABRIKAM}"),
        format!("Fabrikam={FABRIKAM}"),
        format!("home={FABRIKAM}"),
        format!("fr eud={FABRIKAM}"),
        format!("{}={FABRIKAM}", "a".repeat(33)),
        "fabrikam=fabrikamgroup.onmicrosoft.com".to_owned(),
        format!("example={HOME}"),
        format!("fabrikam={FABRIKAM},fabrikam={TAILSPIN}"),
        format!("fabrikam={FABRIKAM},other={FABRIKAM}"),
        format!("={FABRIKAM}"),
    ] {
        let error = parse_guest_tenants(&bad, HOME).unwrap_err().to_string();
        assert!(error.contains("M365_MCP_GUEST_TENANTS"), "{bad}: {error}");
    }
}

#[test]
fn the_service_exists_only_with_tenants_a_client_and_a_home_directory_id() {
    let cfg = config("https://login.microsoftonline.com", &[], Families::NONE);
    assert!(GuestTokens::new(&cfg).is_some());
    let mut none = cfg.clone();
    none.guest_tenants.clear();
    assert!(GuestTokens::new(&none).is_none());
    let mut no_client = cfg.clone();
    no_client.client_id = None;
    assert!(GuestTokens::new(&no_client).is_none());
    let mut domain = Config::new(
        "https://m365-mcp.example",
        "example.net",
        "127.0.0.1:0".parse::<SocketAddr>().unwrap(),
    )
    .unwrap();
    domain.client_id = Some(CLIENT.to_owned());
    domain.guest_tenants = cfg.guest_tenants;
    assert!(GuestTokens::new(&domain).is_none());
}

#[test]
fn the_guest_scopes_are_named_reads_plus_the_writes_that_are_on() {
    let reads = guest_scopes(Families::NONE);
    assert_eq!(
        reads,
        [
            "https://graph.microsoft.com/User.Read",
            "https://graph.microsoft.com/Files.Read.All",
            "https://graph.microsoft.com/Sites.Read.All",
            "https://graph.microsoft.com/Chat.Read",
            "https://graph.microsoft.com/Team.ReadBasic.All",
            "https://graph.microsoft.com/Channel.ReadBasic.All",
            "https://graph.microsoft.com/ChannelMessage.Read.All",
        ]
    );
    let every = guest_scopes(Families::EVERY);
    for scope in [
        "ChatMessage.Send",
        "ChannelMessage.Send",
        "Chat.ReadWrite",
        "Tasks.ReadWrite",
        "Group.Read.All",
        "Notes.ReadWrite.All",
    ] {
        let named = format!("https://graph.microsoft.com/{scope}");
        assert!(every.contains(&named), "{scope}");
        assert!(
            !reads.contains(&named),
            "{scope} asked for with its family off"
        );
    }
    // Nothing a guest has no route to: mail, calendars, contacts, presence,
    // meetings.
    for absent in [
        "Mail.",
        "Calendars.",
        "Presence.",
        "OnlineMeeting",
        "Contacts.",
    ] {
        assert!(
            !every.iter().any(|scope| scope.contains(absent)),
            "{absent} asked of a guest tenant"
        );
    }
    let unique: std::collections::HashSet<_> = every.iter().collect();
    assert_eq!(unique.len(), every.len(), "a scope is named twice");
    let writes = guest_scopes(Families {
        files_write: true,
        sharepoint_write: true,
        ..Families::NONE
    });
    assert!(writes.contains(&"https://graph.microsoft.com/Files.ReadWrite.All".to_owned()));
    assert!(writes.contains(&"https://graph.microsoft.com/Sites.ReadWrite.All".to_owned()));
    assert!(!writes.iter().any(|scope| scope.ends_with(".default")));
}

// ---- capture -------------------------------------------------------------

fn token_response(tid: &str, sub: &str, upn: &str, refresh: &str) -> Vec<u8> {
    json!({
        "token_type": "Bearer",
        "access_token": jwt(&json!({
            "aud": "00000003-0000-0000-c000-000000000000",
            "tid": tid, "sub": sub, "upn": upn,
        })),
        "refresh_token": refresh,
        "expires_in": 3599,
    })
    .to_string()
    .into_bytes()
}

#[test]
fn only_a_home_allowlisted_success_with_a_refresh_token_is_kept() {
    let guests = guests("https://login.microsoftonline.com");
    let key = subject_key(HOME, "sub-j");
    guests.capture(&token_response(HOME, "sub-j", JORDAN, "rt-1"));
    assert_eq!(guests.held_home(&key).as_deref(), Some("rt-1"));
    // Newest wins.
    guests.capture(&token_response(HOME, "sub-j", JORDAN, "rt-2"));
    assert_eq!(guests.held_home(&key).as_deref(), Some("rt-2"));

    // Another tenant's token, somebody off the allowlist, no refresh token,
    // and a body that is not JSON keep nothing.
    guests.capture(&token_response(FABRIKAM, "sub-x", JORDAN, "rt-x"));
    assert!(guests.held_home(&subject_key(FABRIKAM, "sub-x")).is_none());
    guests.capture(&token_response(
        HOME,
        "sub-m",
        "mallory@example.net",
        "rt-m",
    ));
    assert!(guests.held_home(&subject_key(HOME, "sub-m")).is_none());
    guests.capture(
        json!({"access_token": graph_token(HOME, "sub-n")})
            .to_string()
            .as_bytes(),
    );
    assert!(guests.held_home(&subject_key(HOME, "sub-n")).is_none());
    guests.capture(b"not json");
    // Keys are per subject: The principal's token is not the delegate's.
    assert!(guests.held_home(&subject_key(HOME, "sub-l")).is_none());
}

/// Through the proxy's real `/token` handler, for both grant types, and
/// nothing from a refused exchange. The refresh token never reaches the log.
#[tokio::test]
async fn the_proxy_feeds_the_capture_on_both_grants_and_never_from_a_failure() {
    let entra = stub(Arc::new(|seen: &Seen| {
        let form = seen.form();
        match form.get("grant_type").map(String::as_str) {
            Some("authorization_code") => (
                200,
                serde_json::from_slice(&token_response(HOME, "sub-j", JORDAN, "rt-from-code"))
                    .unwrap(),
            ),
            Some("refresh_token") if form.get("refresh_token").is_some_and(|rt| rt == "old") => (
                200,
                serde_json::from_slice(&token_response(HOME, "sub-j", JORDAN, "rt-rotated"))
                    .unwrap(),
            ),
            _ => (
                400,
                json!({"error": "invalid_grant", "error_description": "AADSTS70008: expired",
                       "access_token": jwt(&json!({"aud": "https://graph.microsoft.com", "tid": HOME, "sub": "sub-j", "upn": JORDAN})),
                       "refresh_token": "never-kept"}),
            ),
        }
    }))
    .await;
    let cfg = config(&entra.base, &[JORDAN], Families::NONE);
    let guests = GuestTokens::new(&cfg).unwrap();
    let proxy = crate::oauth_proxy::OAuthProxyState::new(cfg).with_guests(Some(guests.clone()));
    let key = subject_key(HOME, "sub-j");

    let captured = Captured::default();
    let subscriber = tracing_subscriber::fmt()
        .with_writer(captured.clone())
        .with_max_level(tracing::Level::TRACE)
        .without_time()
        .finish();
    let guard = tracing::subscriber::set_default(subscriber);

    let code = crate::oauth_proxy::token(
        State(proxy.clone()),
        "grant_type=authorization_code&code=c&code_verifier=v&redirect_uri=http%3A%2F%2Flocalhost%3A8787%2Fcallback".to_owned(),
    )
    .await;
    assert_eq!(code.status(), StatusCode::OK);
    assert_eq!(guests.held_home(&key).as_deref(), Some("rt-from-code"));

    let refreshed = crate::oauth_proxy::token(
        State(proxy.clone()),
        "grant_type=refresh_token&refresh_token=old".to_owned(),
    )
    .await;
    assert_eq!(refreshed.status(), StatusCode::OK);
    assert_eq!(guests.held_home(&key).as_deref(), Some("rt-rotated"));

    let refused = crate::oauth_proxy::token(
        State(proxy),
        "grant_type=refresh_token&refresh_token=stale".to_owned(),
    )
    .await;
    assert_eq!(refused.status(), StatusCode::BAD_REQUEST);
    assert_eq!(guests.held_home(&key).as_deref(), Some("rt-rotated"));
    drop(guard);

    let logged = String::from_utf8_lossy(&captured.0.lock().unwrap()).into_owned();
    assert!(
        logged.contains("token exchange refused by Entra"),
        "the capture is under a live log: {logged}"
    );
    for secret in ["rt-from-code", "rt-rotated", "never-kept"] {
        assert!(
            !logged.contains(secret),
            "{secret} reached the log: {logged}"
        );
    }
}

// ---- redemption ----------------------------------------------------------

#[tokio::test]
async fn a_home_refresh_token_is_redeemed_at_the_guest_authority_once_and_cached() {
    let entra = stub(Arc::new(|_: &Seen| {
        (200, redeemed(FABRIKAM, "guest-sub", "guest-rt-1"))
    }))
    .await;
    let guests = guests(&entra.base);
    let key = harness_key(JORDAN);
    guests.seed_home(&key, HOME_RT);

    let first = guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    let again = guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    assert_eq!(first, again);
    let requests = entra.token_requests();
    assert_eq!(
        requests.len(),
        1,
        "the second call is served from the cache"
    );
    assert_eq!(requests[0].target, format!("/{FABRIKAM}/oauth2/v2.0/token"));
    let form = requests[0].form();
    assert_eq!(form["grant_type"], "refresh_token");
    assert_eq!(form["refresh_token"], HOME_RT);
    assert_eq!(form["client_id"], CLIENT);
    assert!(form["scope"].contains("https://graph.microsoft.com/Sites.Read.All"));
    assert!(form["scope"].ends_with("offline_access"));
    assert_eq!(
        guests.held_guest(&key, FABRIKAM).as_deref(),
        Some("guest-rt-1")
    );

    // Once the access token is gone, the guest refresh token is used first.
    guests.expire_access();
    guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    let requests = entra.token_requests();
    assert_eq!(requests.len(), 2);
    assert_eq!(requests[1].form()["refresh_token"], "guest-rt-1");
}

#[tokio::test]
async fn a_token_for_another_tenant_or_resource_is_discarded() {
    for answer in [
        redeemed(TAILSPIN, "guest-sub", "rt"),
        json!({"access_token": jwt(&json!({"aud": "api://something-else", "tid": FABRIKAM})),
               "expires_in": 3599}),
    ] {
        let entra = stub(Arc::new(move |_: &Seen| (200, answer.clone()))).await;
        let guests = guests(&entra.base);
        let key = harness_key(JORDAN);
        guests.seed_home(&key, HOME_RT);
        let error = guests
            .access_token(&key, Some(JORDAN), &fabrikam())
            .await
            .unwrap_err();
        assert_eq!(error, GuestError::WrongTenant);
        assert!(guests.held_guest(&key, FABRIKAM).is_none());
    }
}

#[tokio::test]
async fn entra_refusals_become_consent_sign_in_not_a_guest_or_expired() {
    let cases = [
        (
            json!({"error": "invalid_grant", "error_description":
                   "AADSTS65001: The user or administrator has not consented."}),
            "consent",
        ),
        (
            json!({"error": "invalid_client", "error_codes": [700_016]}),
            "consent",
        ),
        (
            json!({"error": "interaction_required", "error_description":
                   "AADSTS50076: Due to a configuration change made by your administrator"}),
            "sign-in",
        ),
        (
            json!({"error": "invalid_grant", "error_description":
                   "AADSTS50020: User account from identity provider does not exist in tenant"}),
            "not-a-guest",
        ),
        (
            json!({"error": "invalid_grant", "error_description":
                   "AADSTS70008: The provided authorization code or refresh token has expired"}),
            "expired",
        ),
        (
            json!({"error": "invalid_grant", "error_description": "AADSTS70043: The refresh token has expired or is invalid due to sign-in frequency checks by conditional access."}),
            "sign-in",
        ),
        (
            json!({"error": "temporarily_unavailable", "error_description": "AADSTS90033: busy"}),
            "upstream",
        ),
    ];
    for (body, kind) in cases {
        let entra = stub(Arc::new(move |_: &Seen| (400, body.clone()))).await;
        let guests = guests(&entra.base);
        let key = harness_key(JORDAN);
        guests.seed_home(&key, HOME_RT);
        let error = guests
            .access_token(&key, Some(JORDAN), &fabrikam())
            .await
            .unwrap_err();
        match (kind, &error) {
            (
                "consent",
                GuestError::ConsentRequired {
                    consent_url,
                    connect_url,
                },
            ) => {
                assert!(
                    consent_url
                        .starts_with(&format!("{}/{FABRIKAM}/v2.0/adminconsent?", entra.base)),
                    "{consent_url}"
                );
                assert!(consent_url.contains(&format!("client_id={CLIENT}")));
                assert!(consent_url.contains("Sites.Read.All"));
                assert!(
                    consent_url
                        .contains("redirect_uri=https%3A%2F%2Fm365-mcp.example%2Foauth%2Fcallback")
                );
                assert!(connect_url.as_deref().is_some_and(|url| {
                    url.starts_with("https://m365-mcp.example/oauth/guest?ticket=")
                }));
            }
            ("sign-in", GuestError::InteractionRequired { connect_url }) => {
                assert!(connect_url.is_some());
            }
            ("not-a-guest", GuestError::NotAGuest) => {}
            ("expired", GuestError::RefreshExpired) => {
                assert!(
                    guests.held_home(&key).is_none(),
                    "an expired refresh token is forgotten"
                );
            }
            ("upstream", GuestError::Upstream { aadsts, .. }) => {
                assert_eq!(aadsts, "AADSTS90033");
            }
            other => panic!("{kind}: {other:?}"),
        }
        let message = error.into_error("fabrikam").message.to_string();
        assert!(message.contains("fabrikam"), "{message}");
        assert!(!message.contains(HOME_RT), "{message}");
    }
}

const GUEST_RT: &str = "guest-refresh-token-0123456789";

/// Entra's answer when the tenant's Conditional Access sign-in frequency has
/// ended the session: 70043 for the refresh token, 70044 for the session.
fn sign_in_frequency(code: u64, by_error_codes: bool) -> Value {
    if by_error_codes {
        json!({"error": "invalid_grant", "error_codes": [code]})
    } else {
        json!({"error": "invalid_grant", "error_description": format!(
            "AADSTS{code}: The refresh token has expired or is invalid due to sign-in \
             frequency checks by conditional access. Trace ID: 0"
        )})
    }
}

#[test]
fn a_session_ended_by_sign_in_frequency_is_a_sign_in_not_an_upstream_refusal() {
    for code in [70043, 70044] {
        for by_error_codes in [true, false] {
            let body = sign_in_frequency(code, by_error_codes).to_string();
            let refusal = classify(body.as_bytes());
            assert_eq!(
                refusal.error,
                GuestError::InteractionRequired { connect_url: None },
                "{body}"
            );
            assert!(refusal.session_ended, "{body}");
        }
    }
    // The control: multi-factor is a sign-in too, and ends no session.
    let mfa = classify(br#"{"error":"interaction_required","error_codes":[50076]}"#);
    assert_eq!(
        mfa.error,
        GuestError::InteractionRequired { connect_url: None }
    );
    assert!(!mfa.session_ended);
    // And the codes mean this only on `invalid_grant`.
    let other = classify(br#"{"error":"server_error","error_codes":[70043]}"#);
    assert!(
        matches!(other.error, GuestError::Upstream { .. }),
        "{:?}",
        other.error
    );
    assert!(!other.session_ended);
}

/// When a guest tenant's sign-in frequency ends the session, the tool must
/// give a new connect link and `list_tenants` must not say `connected`.
#[tokio::test]
async fn an_ended_guest_session_hands_out_a_connect_link_and_forgets_only_the_guest_token() {
    for code in [70043, 70044] {
        let stub = stub(Arc::new(move |seen: &Seen| {
            if seen.target.contains("/oauth2/v2.0/token") {
                (400, sign_in_frequency(code, false))
            } else {
                (200, json!({"id": "x"}))
            }
        }))
        .await;
        let (service, guests) = service(&stub, true);
        let guests = guests.unwrap();
        let key = harness_key(JORDAN);
        guests.seed_home(&key, HOME_RT);
        guests.seed_guest(&key, FABRIKAM, GUEST_RT);
        let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;

        let refused = session
            .call(
                "sharepoint_get_drive",
                json!({"drive_id": "b!d", "tenant": "fabrikam"}),
            )
            .await
            .unwrap_err();
        assert!(
            refused.contains("https://m365-mcp.example/oauth/guest?ticket="),
            "{refused}"
        );
        assert!(!refused.contains(GUEST_RT), "{refused}");
        assert!(!refused.contains(HOME_RT), "{refused}");
        assert!(stub.graph_requests().is_empty(), "nothing reached Graph");
        // Both tokens were tried at the guest authority, the guest one first.
        let tried: Vec<String> = stub
            .token_requests()
            .iter()
            .map(|seen| seen.form()["refresh_token"].clone())
            .collect();
        assert_eq!(tried, [GUEST_RT, HOME_RT]);

        assert_eq!(guests.held_guest(&key, FABRIKAM), None);
        assert_eq!(
            guests.held_home(&key).as_deref(),
            Some(HOME_RT),
            "the guest tenant's refusal says nothing about the home sign-in"
        );
        let listed = session.expect("list_tenants", json!({})).await;
        assert_eq!(listed["homeSignInHeld"], json!(true));
        let fabrikam = listed["tenants"]
            .as_array()
            .unwrap()
            .iter()
            .find(|tenant| tenant["tenant"] == json!("fabrikam"))
            .unwrap();
        assert_eq!(fabrikam["state"], "signInRequired", "{listed}");
    }
}

/// What the guest token learned is not hidden by what the home fallback
/// could not do.
#[tokio::test]
async fn a_sign_in_or_consent_refusal_outranks_a_vaguer_one_from_the_fallback() {
    let fallbacks = [
        json!({"error": "temporarily_unavailable", "error_description": "AADSTS90033: busy"}),
        json!({"error": "invalid_grant", "error_description": "AADSTS70008: expired"}),
    ];
    for fallback in fallbacks {
        let entra = stub(Arc::new(move |seen: &Seen| {
            if seen.form()["refresh_token"] == GUEST_RT {
                (400, sign_in_frequency(70043, true))
            } else {
                (400, fallback.clone())
            }
        }))
        .await;
        let guests = guests(&entra.base);
        let key = harness_key(JORDAN);
        guests.seed_home(&key, HOME_RT);
        guests.seed_guest(&key, FABRIKAM, GUEST_RT);
        let error = guests
            .access_token(&key, Some(JORDAN), &fabrikam())
            .await
            .unwrap_err();
        assert!(
            matches!(
                &error,
                GuestError::InteractionRequired {
                    connect_url: Some(_)
                }
            ),
            "{error:?}"
        );
        assert_eq!(entra.token_requests().len(), 2);
    }

    // With no home sign-in held at all, the guest refusal is still the answer.
    let entra = stub(Arc::new(|_: &Seen| (400, sign_in_frequency(70044, true)))).await;
    let tokens = guests(&entra.base);
    let key = harness_key(JORDAN);
    tokens.seed_guest(&key, FABRIKAM, GUEST_RT);
    let error = tokens
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap_err();
    assert!(
        matches!(
            &error,
            GuestError::InteractionRequired {
                connect_url: Some(_)
            }
        ),
        "{error:?}"
    );

    // A fallback that names consent is as actionable, and it is the later
    // answer, so it stands.
    let entra = stub(Arc::new(|seen: &Seen| {
        if seen.form()["refresh_token"] == GUEST_RT {
            (400, sign_in_frequency(70043, true))
        } else {
            (
                400,
                json!({"error": "invalid_grant", "error_codes": [65_001]}),
            )
        }
    }))
    .await;
    let tokens = guests(&entra.base);
    tokens.seed_home(&key, HOME_RT);
    tokens.seed_guest(&key, FABRIKAM, GUEST_RT);
    let error = tokens
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap_err();
    assert!(
        matches!(error, GuestError::ConsentRequired { .. }),
        "{error:?}"
    );
}

/// The home fallback succeeding is still success, with a fresh guest token.
#[tokio::test]
async fn after_an_ended_guest_session_a_home_token_that_redeems_wins() {
    let entra = stub(Arc::new(|seen: &Seen| {
        if seen.form()["refresh_token"] == GUEST_RT {
            (400, sign_in_frequency(70043, false))
        } else {
            (200, redeemed(FABRIKAM, "g", "fresh-guest-rt"))
        }
    }))
    .await;
    let guests = guests(&entra.base);
    let key = harness_key(JORDAN);
    guests.seed_home(&key, HOME_RT);
    guests.seed_guest(&key, FABRIKAM, GUEST_RT);
    guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    assert_eq!(
        guests.held_guest(&key, FABRIKAM).as_deref(),
        Some("fresh-guest-rt")
    );
}

/// Only an ended session drops the guest token: a tenant asking for
/// multi-factor has not invalidated it.
#[tokio::test]
async fn a_sign_in_demand_that_ends_no_session_keeps_the_guest_token() {
    let entra = stub(Arc::new(|_: &Seen| {
        (
            400,
            json!({"error": "interaction_required", "error_codes": [50076]}),
        )
    }))
    .await;
    let guests = guests(&entra.base);
    let key = harness_key(JORDAN);
    guests.seed_home(&key, HOME_RT);
    guests.seed_guest(&key, FABRIKAM, GUEST_RT);
    let error = guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap_err();
    assert!(
        matches!(error, GuestError::InteractionRequired { .. }),
        "{error:?}"
    );
    assert_eq!(guests.held_guest(&key, FABRIKAM).as_deref(), Some(GUEST_RT));
    assert_eq!(guests.held_home(&key).as_deref(), Some(HOME_RT));
}

#[tokio::test]
async fn without_a_relayed_sign_in_the_call_says_so_and_asks_nothing() {
    let entra = stub(Arc::new(|_: &Seen| (200, redeemed(FABRIKAM, "g", "rt")))).await;
    let guests = guests(&entra.base);
    let error = guests
        .access_token(&harness_key(JORDAN), Some(JORDAN), &fabrikam())
        .await
        .unwrap_err();
    assert_eq!(error, GuestError::NoHomeRefresh);
    assert!(entra.seen().is_empty());
    assert!(
        error
            .into_error("fabrikam")
            .message
            .contains("reconnect the connector")
    );
}

/// The delegate never gets a token redeemed from the principal's refresh token, nor the
/// guest token cached for him.
#[tokio::test]
async fn no_token_crosses_subjects() {
    let entra = stub(Arc::new(|_: &Seen| (200, redeemed(FABRIKAM, "g", "rt")))).await;
    let guests = guests(&entra.base);
    let jordan = harness_key(JORDAN);
    guests.seed_home(&jordan, HOME_RT);
    guests
        .access_token(&jordan, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    let error = guests
        .access_token(&harness_key(LENA), Some(LENA), &fabrikam())
        .await
        .unwrap_err();
    assert_eq!(error, GuestError::NoHomeRefresh);
    assert_eq!(entra.token_requests().len(), 1);
}

// ---- interactive fallback -------------------------------------------------

fn connect_ticket(url: &str) -> String {
    url.split("ticket=").nth(1).unwrap().to_owned()
}

async fn consent_error(guests: &GuestTokens, key: &str, username: &str) -> String {
    match guests
        .access_token(key, Some(username), &fabrikam())
        .await
        .unwrap_err()
    {
        GuestError::InteractionRequired {
            connect_url: Some(url),
        } => url,
        other => panic!("{other:?}"),
    }
}

fn sign_in_answer(tid: &str, idp: &str, address: &str) -> Value {
    json!({
        "expires_in": 3599,
        "access_token": jwt(&json!({
            "aud": "https://graph.microsoft.com", "tid": tid, "idp": idp,
            "email": address, "unique_name": address,
        })),
        "refresh_token": "interactive-rt",
    })
}

#[tokio::test]
async fn a_connect_link_signs_in_at_the_guest_authority_once_and_binds_only_the_asker() {
    let answer = Arc::new(Mutex::new(json!({})));
    let reply = answer.clone();
    let entra = stub(Arc::new(move |seen: &Seen| {
        if seen
            .form()
            .get("grant_type")
            .is_some_and(|grant| grant == "refresh_token")
        {
            (
                400,
                json!({"error": "interaction_required", "error_codes": [50_076]}),
            )
        } else {
            (200, reply.lock().unwrap().clone())
        }
    }))
    .await;
    let guests = guests(&entra.base);
    let key = harness_key(JORDAN);
    guests.seed_home(&key, HOME_RT);
    let home_idp = format!("https://sts.windows.net/{HOME}/");

    for (tid, idp, address, kept) in [
        (
            FABRIKAM,
            home_idp.as_str(),
            "someone.else@example.net",
            false,
        ),
        (
            FABRIKAM,
            "https://sts.windows.net/00000000-0000-0000-0000-000000000bad/",
            JORDAN,
            false,
        ),
        (TAILSPIN, home_idp.as_str(), JORDAN, false),
        (
            FABRIKAM,
            home_idp.as_str(),
            "Jordan.Example@example.net",
            true,
        ),
    ] {
        *answer.lock().unwrap() = sign_in_answer(tid, idp, address);
        let link = consent_error(&guests, &key, JORDAN).await;
        let ticket = connect_ticket(&link);
        let authorize = guests.start(&ticket).unwrap();
        assert!(
            authorize.starts_with(&format!("{}/{FABRIKAM}/oauth2/v2.0/authorize?", entra.base)),
            "{authorize}"
        );
        let query: HashMap<String, String> =
            url::form_urlencoded::parse(authorize.split('?').nth(1).unwrap().as_bytes())
                .into_owned()
                .collect();
        assert_eq!(query["code_challenge_method"], "S256");
        assert_eq!(query["login_hint"], JORDAN);
        assert_eq!(
            query["redirect_uri"],
            "https://m365-mcp.example/oauth/callback"
        );
        assert!(guests.start(&ticket).is_err(), "a ticket works once");
        assert!(guests.owns_state(&query["state"]));

        let pairs = HashMap::from([
            ("state".to_owned(), query["state"].clone()),
            ("code".to_owned(), "the-code".to_owned()),
        ]);
        let (status, body) = guests.finish(&pairs).await;
        let exchange = entra.token_requests().last().unwrap().form();
        assert_eq!(exchange["grant_type"], "authorization_code");
        assert_eq!(exchange["code"], "the-code");
        assert!(!exchange["code_verifier"].is_empty());
        assert_eq!(
            guests.held_guest(&key, FABRIKAM).is_some(),
            kept,
            "{tid} {idp} {address}: {status} {body}"
        );
        assert_eq!(status == StatusCode::OK, kept, "{body}");
        assert!(!guests.owns_state(&query["state"]), "a state works once");
    }
    // Connected now: the next call needs no refresh at all.
    let before = entra.token_requests().len();
    guests
        .access_token(&key, Some(JORDAN), &fabrikam())
        .await
        .unwrap();
    assert_eq!(entra.token_requests().len(), before);
}

#[tokio::test]
async fn the_callback_serves_guest_sign_ins_and_admin_consent_and_nothing_else_changes() {
    let entra = stub(Arc::new(|_: &Seen| {
        (400, json!({"error": "interaction_required"}))
    }))
    .await;
    let cfg = config(&entra.base, &[JORDAN], Families::NONE);
    let guests = GuestTokens::new(&cfg).unwrap();
    let key = harness_key(JORDAN);
    guests.seed_home(&key, HOME_RT);
    let ticket = connect_ticket(&consent_error(&guests, &key, JORDAN).await);
    let authorize = guests.start(&ticket).unwrap();
    let state = url::form_urlencoded::parse(authorize.split('?').nth(1).unwrap().as_bytes())
        .find(|(name, _)| name == "state")
        .unwrap()
        .1
        .into_owned();

    let with = crate::oauth_proxy::OAuthProxyState::new(cfg.clone()).with_guests(Some(guests));
    let without = crate::oauth_proxy::OAuthProxyState::new(cfg);
    let callback = |proxy: crate::oauth_proxy::OAuthProxyState, query: String| async move {
        crate::oauth_proxy::callback(State(proxy), axum::extract::RawQuery(Some(query))).await
    };

    // A guest sign-in's own error is answered here, never redirected.
    let guest = callback(with.clone(), format!("state={state}&error=access_denied")).await;
    assert_eq!(guest.status(), StatusCode::BAD_REQUEST);
    assert!(guest.headers().get("location").is_none());

    let consent = callback(
        with.clone(),
        format!("admin_consent=True&tenant={FABRIKAM}&state=adminconsent"),
    )
    .await;
    assert_eq!(consent.status(), StatusCode::OK);
    assert!(consent.headers().get("location").is_none());

    // With the feature off the same requests meet the old callback.
    let off = callback(without, "admin_consent=True&state=adminconsent".to_owned()).await;
    assert_eq!(off.status(), StatusCode::BAD_REQUEST);
}

#[tokio::test]
async fn the_connect_route_needs_a_live_ticket() {
    let guests = guests("https://login.microsoftonline.com");
    let response = connect(
        State(guests),
        axum::extract::RawQuery(Some("ticket=made-up".to_owned())),
    )
    .await;
    assert_eq!(response.status(), StatusCode::BAD_REQUEST);
}

// ---- through the MCP transport --------------------------------------------

fn files_on() -> Families {
    Families {
        files_write: true,
        search: true,
        teams_write: true,
        planner: true,
        onenote: true,
        ..Families::NONE
    }
}

fn service(stub: &Stub, with_guests: bool) -> (M365McpService, Option<GuestTokens>) {
    let cfg = config(&stub.base, &[JORDAN, LENA], files_on());
    let guests = with_guests.then(|| GuestTokens::new(&cfg).unwrap());
    let service = M365McpService::with_cursors(
        GraphClient::with_base_url(format!("{}/v1.0", stub.base)),
        CursorStore::default(),
    )
    .with_sharepoint(true)
    .with_families(files_on())
    .with_guests(guests.clone());
    (service, guests)
}

fn graph_and_entra() -> Responder {
    Arc::new(|seen: &Seen| {
        if seen.target.contains("/oauth2/v2.0/token") {
            return (200, redeemed(FABRIKAM, "guest-sub", "guest-rt"));
        }
        if seen.target.contains("/children") && !seen.target.contains("skiptoken") {
            return (
                200,
                json!({"value": [], "@odata.nextLink":
                       "https://graph.microsoft.com/v1.0/drives/b!d/root/children?$skiptoken=x"}),
            );
        }
        (200, json!({"id": "x", "name": "n", "value": []}))
    })
}

#[tokio::test]
async fn a_tenant_argument_sends_that_tenants_token_to_graph_and_names_the_tenant() {
    let stub = stub(graph_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;

    let home = session
        .expect("sharepoint_get_drive", json!({"drive_id": "b!d"}))
        .await;
    assert!(home.get("tenant").is_none(), "{home}");
    let guest = session
        .expect(
            "sharepoint_get_drive",
            json!({"drive_id": "b!d", "tenant": "fabrikam"}),
        )
        .await;
    assert_eq!(guest["tenant"], "fabrikam");
    assert_eq!(guest["tenantId"], FABRIKAM);
    let graph = stub.graph_requests();
    assert_eq!(graph.len(), 2);
    assert_eq!(
        graph[0].authorization.as_deref(),
        Some("Bearer stub-access-token")
    );
    let guest_bearer = graph[1].authorization.clone().unwrap();
    assert!(guest_bearer.starts_with("Bearer "), "{guest_bearer}");
    let claims = Claims::of(guest_bearer.trim_start_matches("Bearer ")).unwrap();
    assert_eq!(claims.tid, FABRIKAM);
    // `home` and an omitted tenant are the same call.
    session
        .expect(
            "sharepoint_get_drive",
            json!({"drive_id": "b!d", "tenant": "home"}),
        )
        .await;
    assert_eq!(
        stub.graph_requests()[2].authorization.as_deref(),
        Some("Bearer stub-access-token")
    );
}

#[tokio::test]
async fn an_unknown_tenant_a_guest_onedrive_and_a_non_file_tool_are_refused_first() {
    let stub = stub(graph_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;

    let unknown = session
        .call(
            "sharepoint_get_drive",
            json!({"drive_id": "b!d", "tenant": "contoso"}),
        )
        .await
        .unwrap_err();
    assert!(unknown.contains("list_tenants"), "{unknown}");
    for (tool, arguments) in [
        ("sharepoint_get_my_onedrive", json!({"tenant": "fabrikam"})),
        (
            "sharepoint_read_file",
            json!({"item_id": "01ABC", "tenant": "fabrikam"}),
        ),
    ] {
        let refused = session.call(tool, arguments).await.unwrap_err();
        assert!(refused.contains("no OneDrive"), "{tool}: {refused}");
    }
    // A home-only tool refuses a tenant rather than running at home.
    for tool in ["list_mail_folders", "list_events"] {
        let refused = session
            .call(tool, json!({"tenant": "fabrikam"}))
            .await
            .unwrap_err();
        assert!(refused.contains("home tenant only"), "{tool}: {refused}");
    }
    assert!(stub.seen().is_empty(), "{:?}", stub.seen());
}

#[tokio::test]
async fn a_handle_issued_in_one_tenant_is_refused_in_another() {
    let stub = stub(graph_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;

    let page = session
        .expect(
            "sharepoint_list_items",
            json!({"drive_id": "b!d", "tenant": "fabrikam"}),
        )
        .await;
    let handle = page["next_link"].as_str().unwrap().to_owned();
    let refused = session
        .call(
            "sharepoint_list_items",
            json!({"drive_id": "b!d", "next_link": handle}),
        )
        .await
        .unwrap_err();
    assert!(refused.contains("next_link"), "{refused}");
    session
        .expect(
            "sharepoint_list_items",
            json!({"drive_id": "b!d", "next_link": handle, "tenant": "fabrikam"}),
        )
        .await;
}

#[tokio::test]
async fn the_tool_list_carries_tenant_on_file_tools_only_and_nothing_when_off() {
    let stub = stub(graph_and_entra()).await;
    for on in [true, false] {
        let (service, _) = service(&stub, on);
        let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
        let tools = session.tools().await;
        for tool in &tools {
            for key in ["$schema", "title"] {
                assert_eq!(tool["inputSchema"].get(key), None, "{tool}");
            }
        }
        let takes = |name: &str| {
            tools
                .iter()
                .find(|tool| tool["name"] == json!(name))
                .unwrap_or_else(|| panic!("{name} missing"))["inputSchema"]["properties"]
                .get("tenant")
                .cloned()
        };
        for file_tool in [
            "sharepoint_get_drive",
            "sharepoint_list_list_items",
            "upload_file",
            "search_files",
        ] {
            let tenant = takes(file_tool);
            assert_eq!(tenant.is_some(), on, "{file_tool}");
            if let Some(tenant) = tenant {
                assert_eq!(tenant["enum"], json!(["home", "fabrikam", "tailspin"]));
            }
        }
        for guest_tool in [
            "list_chats",
            "list_channel_messages",
            "send_chat_message",
            "create_chat",
            "mark_chat_read",
            "edit_chat_message",
            "list_my_plans",
            "create_planner_task",
            "list_notebooks",
            "create_page",
        ] {
            assert_eq!(takes(guest_tool).is_some(), on, "{guest_tool}");
        }
        for home_only in [
            "list_mail_folders",
            "list_events",
            "search_teams_messages",
            "whoami",
        ] {
            assert!(takes(home_only).is_none(), "{home_only}");
        }
        let lists_tenants = tools
            .iter()
            .any(|tool| tool["name"] == json!("list_tenants"));
        assert_eq!(lists_tenants, on);
        if let Some(tool) = tools
            .iter()
            .find(|tool| tool["name"] == json!("list_tenants"))
        {
            assert_eq!(tool["annotations"]["readOnlyHint"], json!(true));
        }
    }
}

#[tokio::test]
async fn list_tenants_reports_each_tenant_for_the_caller() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.contains(TAILSPIN) {
            (
                400,
                json!({"error": "invalid_grant", "error_codes": [65_001]}),
            )
        } else if seen.target.contains("/oauth2/v2.0/token") {
            (200, redeemed(FABRIKAM, "g", "rt"))
        } else {
            (200, json!({"id": "x"}))
        }
    }))
    .await;
    let (service, guests) = service(&stub, true);
    let guests = guests.unwrap();
    guests.seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
    session
        .expect(
            "sharepoint_get_drive",
            json!({"drive_id": "b!d", "tenant": "fabrikam"}),
        )
        .await;
    let refused = session
        .call(
            "sharepoint_get_drive",
            json!({"drive_id": "b!d", "tenant": "tailspin"}),
        )
        .await
        .unwrap_err();
    assert!(refused.contains("adminconsent"), "{refused}");
    let listed = session.expect("list_tenants", json!({})).await;
    assert_eq!(listed["homeSignInHeld"], json!(true));
    let state = |alias: &str| {
        listed["tenants"]
            .as_array()
            .unwrap()
            .iter()
            .find(|tenant| tenant["tenant"] == json!(alias))
            .unwrap()["state"]
            .clone()
    };
    assert_eq!(state("fabrikam"), "connected");
    assert_eq!(state("tailspin"), "consentRequired");

    // The delegate sees none of the principal's state.
    let lena =
        crate::teams::tests::service_session(service_for_lena(&stub, guests), Some(LENA)).await;
    let hers = lena.expect("list_tenants", json!({})).await;
    assert_eq!(hers["homeSignInHeld"], json!(false));
    assert!(
        hers["tenants"]
            .as_array()
            .unwrap()
            .iter()
            .all(|tenant| tenant["state"] == json!("notTriedYet"))
    );
}

fn service_for_lena(stub: &Stub, guests: GuestTokens) -> M365McpService {
    M365McpService::with_cursors(
        GraphClient::with_base_url(format!("{}/v1.0", stub.base)),
        CursorStore::default(),
    )
    .with_sharepoint(true)
    .with_families(files_on())
    .with_guests(Some(guests))
}

#[tokio::test]
async fn the_description_names_the_guest_tenants_only_when_on() {
    let stub = stub(graph_and_entra()).await;
    for on in [true, false] {
        let (service, _) = service(&stub, on);
        let instructions = rmcp::ServerHandler::get_info(&service)
            .instructions
            .unwrap_or_default();
        assert_eq!(
            instructions.contains("Guest tenants:"),
            on,
            "{instructions}"
        );
        assert_eq!(instructions.contains("fabrikam, tailspin"), on);
    }
}

/// Captures the process's own log.
#[derive(Clone, Default)]
struct Captured(Arc<Mutex<Vec<u8>>>);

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

/// A Graph stub for the Teams, Planner and `OneNote` calls: `/me` answers an
/// object id, everything else an empty page.
fn teams_and_entra() -> Responder {
    Arc::new(|seen: &Seen| {
        if seen.target.contains("/oauth2/v2.0/token") {
            return (200, redeemed(FABRIKAM, "guest-sub", "guest-rt"));
        }
        if seen.target.starts_with("/v1.0/me?") || seen.target == "/v1.0/me" {
            return (
                200,
                json!({"id": "0b7a3c1d-1111-2222-3333-444455556666",
                       "userPrincipalName": "jordan.example_example.net#EXT#@fabrikam.example"}),
            );
        }
        (200, json!({"value": [], "id": "x"}))
    })
}

#[tokio::test]
async fn teams_planner_and_onenote_run_in_the_guest_tenant_with_its_token() {
    let stub = stub(teams_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
    let group = "6c1e2b3a-aaaa-bbbb-cccc-0123456789ab";
    for (tool, arguments, route) in [
        (
            "list_chats",
            json!({"tenant": "fabrikam"}),
            "/v1.0/me/chats",
        ),
        (
            "list_joined_teams",
            json!({"tenant": "fabrikam"}),
            "/v1.0/me/joinedTeams",
        ),
        (
            "list_my_plans",
            json!({"tenant": "fabrikam"}),
            "/v1.0/me/planner/plans",
        ),
        (
            "list_notebooks",
            json!({"tenant": "fabrikam", "group_id": group}),
            "/v1.0/groups/6c1e2b3a-aaaa-bbbb-cccc-0123456789ab/onenote/notebooks",
        ),
    ] {
        let before = stub.graph_requests().len();
        let out = session.expect(tool, arguments).await;
        assert_eq!(out["tenant"], "fabrikam", "{tool}");
        let graph = stub.graph_requests();
        let sent = &graph[before];
        assert!(
            sent.target.starts_with(route),
            "{tool} reached {}",
            sent.target
        );
        let bearer = sent.authorization.clone().unwrap();
        let claims = Claims::of(bearer.trim_start_matches("Bearer ")).unwrap();
        assert_eq!(claims.tid, FABRIKAM, "{tool} went with the home token");
    }
}

/// A chat read-state write names the user as the guest object `/me` answered
/// in that tenant, and the tenant as the guest tenant, never the home one.
#[tokio::test]
async fn a_chat_read_state_write_in_a_guest_tenant_names_that_tenant() {
    let stub = stub(teams_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
    session
        .expect(
            "mark_chat_read",
            json!({"chat_id": "19:abc@thread.v2", "tenant": "fabrikam"}),
        )
        .await;
    let write = stub
        .graph_requests()
        .into_iter()
        .find(|seen| seen.target.contains("markChatReadForUser"))
        .unwrap();
    let body: Value = serde_json::from_str(&write.body).unwrap();
    assert_eq!(body["user"]["tenantId"], FABRIKAM);
    assert_eq!(body["user"]["id"], "0b7a3c1d-1111-2222-3333-444455556666");
}

/// A guest has no `OneNote` of their own in another tenant, so a notebook
/// call there without a group or site is refused before any token is asked
/// for or any Graph request made; at home the same call is the caller's own.
#[tokio::test]
async fn a_guest_onenote_call_needs_a_group_or_a_site() {
    let stub = stub(teams_and_entra()).await;
    let (service, guests) = service(&stub, true);
    guests.unwrap().seed_home(&harness_key(JORDAN), HOME_RT);
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
    let refused = session
        .call("list_notebooks", json!({"tenant": "fabrikam"}))
        .await
        .unwrap_err();
    assert!(refused.contains("no OneNote of your own"), "{refused}");
    assert!(stub.graph_requests().is_empty(), "{:?}", stub.seen());
    session.expect("list_notebooks", json!({})).await;
    assert!(
        stub.graph_requests()[0]
            .target
            .starts_with("/v1.0/me/onenote/notebooks")
    );
}
