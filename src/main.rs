#![forbid(unsafe_code)]

mod attachments;
mod auth;
mod body_limit;
mod config;
mod contacts;
mod contacts_extra;
mod contacts_write;
mod content_sandbox;
mod cursor;
mod delegate;
mod directory;
mod draft_ledger;
mod draft_successors;
mod drafts;
mod error_page;
mod extract;
mod family;
mod files_lifecycle;
mod files_write;
mod graph;
mod guest;
mod links;
mod mail_triage;
mod mailbox_rules;
mod mailbox_settings;
mod mailbox_settings_write;
mod mcp;
mod meeting_message;
mod meetings;
mod meetings_more;
mod meetings_write;
mod missing;
mod oauth_metadata;
mod oauth_proxy;
mod oauth_redirect;
mod onenote;
mod orders;
mod planner;
mod presence;
mod profile;
mod rate_limit;
mod rooms;
mod scheduling;
mod search;
mod self_writes;
mod session;
mod sharepoint;
mod sharepoint_content;
mod sharepoint_pages;
mod sharepoint_write;
mod start_page;
mod tasks;
mod tasks_checklist;
mod tasks_write;
mod teams;
mod teams_digest;
mod teams_members;
mod teams_more;
mod teams_triage;
mod teams_write;
mod tool_access;
mod untrusted;
mod views;

#[cfg(test)]
mod calendar_tests;
#[cfg(test)]
mod tool_hints_tests;

use std::sync::Arc;
use std::time::Duration;

use anyhow::{Context, Result};
use axum::Router;
use axum::extract::State;
use axum::http::{HeaderName, HeaderValue, Method, StatusCode, header};
use axum::middleware;
use axum::response::{IntoResponse, Response};
use axum::routing::{get, post};
use rmcp::transport::streamable_http_server::{StreamableHttpServerConfig, StreamableHttpService};
use serde_json::json;
use tokio::net::TcpListener;
use tower_http::cors::{AllowOrigin, CorsLayer};
use tower_http::trace::{DefaultOnResponse, TraceLayer};
use tracing::Level;
use tracing::{info, warn};

use crate::auth::{AuthState, EntraValidator, bearer_auth};
use crate::config::{Config, SERVER_NAME};
use crate::graph::GraphClient;
use crate::mcp::M365McpService;
use crate::oauth_metadata::{authorization_server_metadata, protected_resource_metadata, register};

/// Below the 10 seconds `docker stop` waits before it kills the process.
const SHUTDOWN_DRAIN: Duration = Duration::from_secs(8);

fn main() -> Result<()> {
    // `m365-mcp extract-text <format>` is the document text extractor, run
    // by the server as a child so a parser's panic cannot abort it; see
    // `extract`. It answers before any runtime, config or logging exists.
    let args: Vec<String> = std::env::args().collect();
    if let Some(status) = extract::child_main(&args) {
        std::process::exit(status);
    }
    match args.get(1).map(String::as_str) {
        None => {}
        Some("--check-config") => return check_config(),
        Some(other) => anyhow::bail!("unknown option {other}; the only one is --check-config"),
    }
    tokio::runtime::Builder::new_multi_thread()
        .enable_all()
        .build()?
        .block_on(run())
}

/// Reads all settings, prints what they lead to and exits. Contacts nobody.
#[allow(clippy::print_stdout)]
fn check_config() -> Result<()> {
    let cfg = Config::from_env()?;
    let service = build_service(
        GraphClient::new(),
        cfg.delegate.clone(),
        cfg.sharepoint,
        cfg.event_responses,
        cfg.families,
    )
    .with_guests(guest::GuestTokens::new(&cfg))
    .with_tool_access(&cfg.tool_access)?;
    let tools = service.advertised_tools();
    println!("Settings are valid.");
    for name in config::unknown_settings() {
        println!("Unknown setting, ignored: {name}");
    }
    println!("Address:    {}", cfg.mcp_resource);
    println!("Directory:  {}", cfg.tenant_id);
    println!(
        "Sign-in:    {}",
        if cfg.client_id.is_some() {
            "on"
        } else {
            "off, M365_MCP_CLIENT_ID is not set"
        }
    );
    println!("Tools ({}):", tools.len());
    for tool in tools {
        let reads = tool.annotations.as_ref().and_then(|a| a.read_only_hint) == Some(true);
        println!(
            "  {} ({})",
            tool.name,
            if reads { "reads" } else { "changes data" }
        );
    }
    Ok(())
}

async fn run() -> Result<()> {
    init_tracing();
    let cfg = Config::from_env()?;
    let bind_addr = cfg.bind_addr;
    let app = build_app(cfg.clone())?;
    let listener = listen(bind_addr, "M365_MCP_BIND_ADDR").await?;
    info!(
        %bind_addr,
        resource = %cfg.mcp_resource,
        tenant = %cfg.tenant_id,
        entra_configured = cfg.client_id.is_some(),
        "m365-mcp listening"
    );
    if cfg.client_id.is_none() {
        warn!(
            "M365_MCP_CLIENT_ID is empty; health and metadata work, but /authorize is unavailable. See README."
        );
    }
    serve(listener, app).await
}

/// Opens the port. The error names the address and the setting it comes from.
async fn listen(address: std::net::SocketAddr, setting: &str) -> Result<TcpListener> {
    TcpListener::bind(address)
        .await
        .with_context(|| format!("cannot listen on {address} ({setting})"))
}

/// Serves until SIGTERM or SIGINT, then lets running requests finish for up
/// to [`SHUTDOWN_DRAIN`].
async fn serve(listener: TcpListener, app: Router) -> Result<()> {
    tokio::select! {
        result = axum::serve(listener, app).with_graceful_shutdown(shutdown_signal()) => result?,
        // An open SSE stream never finishes by itself.
        () = async {
            shutdown_signal().await;
            tokio::time::sleep(SHUTDOWN_DRAIN).await;
        } => {}
    }
    Ok(())
}

/// An origin without a port allows every port. rmcp wants that said with `:*`:
/// it warns about a bare one and will stop matching other ports.
fn transport_origins(cfg: &Config) -> Vec<String> {
    let has_port = |origin: &str| {
        origin
            .parse::<axum::http::Uri>()
            .is_ok_and(|uri| uri.port().is_some())
    };
    cfg.allowed_origins
        .iter()
        .map(|origin| format!("{origin}{}", if has_port(origin) { "" } else { ":*" }))
        .collect()
}

fn build_app(cfg: Config) -> Result<Router> {
    let graph = GraphClient::new();
    let allowed_hosts = cfg.allowed_hosts.clone();
    let allowed_origins = transport_origins(&cfg);
    let auth_state = AuthState {
        resource_url: cfg.resource_url.clone(),
        graph_scopes: cfg.graph_scopes(),
        validator: EntraValidator::new(&cfg),
        sessions: Arc::new(session::CappedSessionManager::new()),
    };
    let guests = guest::GuestTokens::new(&cfg);
    let mcp_routes = mcp_routes(
        graph,
        draft_ledger(config::state_dir_from_env().as_deref()),
        guests.clone(),
        cfg.delegate.clone(),
        cfg.sharepoint,
        cfg.event_responses,
        cfg.families,
        &cfg.tool_access,
        auth_state,
        StreamableHttpServerConfig::default()
            .with_allowed_hosts(allowed_hosts)
            // Origin validation is a transport MUST; the CORS layer below only
            // shapes browser preflights and rejects nothing on its own.
            .with_allowed_origins(allowed_origins),
    )?;

    let limiter = Arc::new(rate_limit::TokenBucket::new(
        cfg.oauth_rate_limit_burst,
        cfg.oauth_rate_limit_replenish,
    ));

    // `.layer` only covers routes declared before it, so `/oauth/callback` is
    // added afterwards and stays unlimited on purpose: it is Entra completing
    // a sign-in a user already passed, and dropping it strands them mid-flow
    // with a code they cannot exchange.
    let oauth_routes = Router::new()
        .route("/authorize", get(oauth_proxy::authorize))
        .route("/token", post(oauth_proxy::token))
        .layer(middleware::from_fn_with_state(
            limiter.clone(),
            oauth_rate_limit,
        ))
        .route("/oauth/callback", get(oauth_proxy::callback))
        .layer(middleware::from_fn(error_page::readable))
        .with_state(oauth_proxy::OAuthProxyState::new(cfg.clone()).with_guests(guests.clone()));

    // `/oauth/guest` starts a guest-tenant sign-in from a one-time link a tool
    // handed out; rate-limited like the other unauthenticated OAuth routes.
    let guest_routes = guests.map_or_else(Router::new, |guests| {
        Router::new()
            .route("/oauth/guest", get(guest::connect))
            .layer(middleware::from_fn_with_state(
                limiter.clone(),
                oauth_rate_limit,
            ))
            .layer(middleware::from_fn(error_page::readable))
            .with_state(guests)
    });

    let register_route = Router::new()
        .route("/register", post(register))
        .layer(middleware::from_fn_with_state(limiter, oauth_rate_limit))
        .with_state(cfg.clone());

    Ok(Router::new()
        .route(
            "/",
            get(start_page::show).with_state(start_page::StartPage::new(&cfg.mcp_resource)),
        )
        .route("/health", get(health))
        .route(
            "/.well-known/oauth-protected-resource",
            get(protected_resource_metadata),
        )
        .route(
            "/.well-known/oauth-protected-resource/mcp",
            get(protected_resource_metadata),
        )
        .route(
            "/.well-known/oauth-authorization-server",
            get(authorization_server_metadata),
        )
        .route(
            "/.well-known/oauth-authorization-server/mcp",
            get(authorization_server_metadata),
        )
        .route(
            "/.well-known/openid-configuration",
            get(authorization_server_metadata),
        )
        .merge(register_route)
        .merge(oauth_routes)
        .merge(guest_routes)
        .merge(mcp_routes)
        // One INFO line per request. Without it the only observable failures
        // are the ones that happen to `warn!`, and a client that silently
        // gives up — the exact shape of "connect failed" — leaves no trace at
        // all. Method and path only, never a header value, query string or
        // body: bearers, authorization codes and `code_verifier`s all pass
        // here, and a User-Agent or Origin is whatever the caller chose to
        // send. `client` names which known client it was from a fixed set, and
        // `has_origin` whether a browser sent it.
        .layer(
            TraceLayer::new_for_http()
                .make_span_with(|request: &axum::http::Request<axum::body::Body>| {
                    tracing::info_span!(
                        "http.request",
                        method = auth::method_class(request.method()),
                        path = request.uri().path(),
                        client = client_class(request.headers().get(header::USER_AGENT)),
                        has_origin = request.headers().contains_key(header::ORIGIN),
                    )
                })
                .on_response(DefaultOnResponse::new().level(Level::INFO)),
        )
        .layer(cors_layer(&cfg))
        .with_state(cfg))
}

/// The draft ledger: on disk under `M365_MCP_STATE_DIR` when it is set, in
/// memory otherwise. A state file that cannot be read is logged and the
/// ledger kept in memory, so a damaged file is never overwritten and the
/// server still starts.
fn draft_ledger(state_dir: Option<&std::path::Path>) -> draft_ledger::DraftLedger {
    let Some(dir) = state_dir else {
        tracing::warn!(
            env = config::ENV_STATE_DIR,
            "no state directory configured; draft records are kept in memory and a restart \
             forgets which drafts the draft tools wrote"
        );
        return draft_ledger::DraftLedger::in_memory();
    };
    match draft_ledger::DraftLedger::with_backend(Box::new(draft_ledger::FileBackend::in_dir(dir)))
    {
        Ok(ledger) => {
            tracing::info!(dir = %dir.display(), "draft ledger kept on disk");
            ledger
        }
        Err(error) => {
            tracing::error!(
                dir = %dir.display(),
                error = %error,
                "the draft ledger could not be read; keeping records in memory and leaving the \
                 file untouched"
            );
            draft_ledger::DraftLedger::in_memory()
        }
    }
}

/// What the transport calls once per MCP session. **One cursor store for the
/// process, not one per session**: a client that reconnects mid-traversal still
/// holds handles worth following. `M365McpService::new`, which makes a store of
/// its own, exists only under `cfg(test)`, so a production path cannot quietly
/// go back to one store per session. Every session is a clone of the one
/// service [`build_service`] made, so all of them advertise the same tools.
fn service_factory(
    service: M365McpService,
) -> impl Fn() -> Result<M365McpService, std::io::Error> + Send + Sync + 'static {
    move || Ok(service.clone())
}

/// The process's one service: the shared cursor store, on a delegate
/// deployment the delegate and its tools, with `M365_MCP_SHAREPOINT=read`
/// the SharePoint and OneDrive read tools, and with
/// `M365_MCP_EVENT_RESPONSES=on` the owner mount's `respond_to_event`.
fn build_service(
    graph: GraphClient,
    delegate: Option<crate::config::Delegate>,
    sharepoint: bool,
    event_responses: bool,
    families: config::Families,
) -> M365McpService {
    M365McpService::with_cursors(graph, cursor::CursorStore::default())
        .with_delegate(delegate)
        .with_sharepoint(sharepoint)
        .with_event_responses(event_responses)
        .with_families(families)
}

/// `/mcp`: authentication, then session admission, then the transport.
///
/// One manager serves all three, taken from `auth_state`, so the owner check,
/// the cap and the transport cannot disagree about which sessions exist.
/// Admission sits inside authentication so an anonymous caller is a 401 and
/// never holds a reservation.
// Nine: the service's switches, read off `cfg` one by one so a test can
// build any combination; bundling them would only move the list.
#[allow(clippy::too_many_arguments)]
fn mcp_routes<S: Clone + Send + Sync + 'static>(
    graph: GraphClient,
    drafts: draft_ledger::DraftLedger,
    guests: Option<guest::GuestTokens>,
    delegate: Option<crate::config::Delegate>,
    sharepoint: bool,
    event_responses: bool,
    families: config::Families,
    tool_access: &tool_access::ToolAccess,
    mut auth_state: AuthState,
    transport: StreamableHttpServerConfig,
) -> Result<Router<S>> {
    // **The challenge's scopes are read off the service itself.** Taken from
    // `cfg` separately, a delegate deployment whose service lost its delegate
    // would still challenge, advertise and report `delegateMode` as one, while
    // listing no write tool and routing the delegate's reads to her own `/me`: a
    // mailbox that looks empty, with nothing saying why. Read here, a service
    // without its delegate also challenges for the owner's scopes, which
    // `a_delegate_mount_challenges_and_advertises_the_delegate_scopes` sees.
    let service = build_service(graph, delegate, sharepoint, event_responses, families)
        .with_guests(guests)
        .with_draft_ledger(drafts)
        .with_tool_access(tool_access)?;
    auth_state.graph_scopes = config::requested_scopes(
        service.delegate.as_ref(),
        service.sharepoint(),
        service.event_responses(),
        service.families(),
    );
    let sessions = Arc::clone(&auth_state.sessions);
    let mcp_service = StreamableHttpService::new(
        service_factory(service),
        Arc::clone(&sessions),
        // rmcp's own limit is 4 MiB, less than a 4 MiB file as base64.
        transport.with_max_request_body_bytes(body_limit::MAX_BODY_BYTES),
    );
    Ok(Router::new()
        .nest_service("/mcp", mcp_service)
        .layer(middleware::from_fn(body_limit::bounded_body))
        .layer(middleware::from_fn_with_state(
            sessions,
            session::admit_new_sessions,
        ))
        .layer(middleware::from_fn_with_state(auth_state, bearer_auth)))
}

/// Which known MCP client a request came from, judged from its User-Agent
/// and reported from a fixed set, so the access log can tell clients apart
/// without carrying a header value the caller chose.
fn client_class(user_agent: Option<&HeaderValue>) -> &'static str {
    let Some(agent) = user_agent.and_then(|value| value.to_str().ok()) else {
        return "-";
    };
    let agent = agent.to_ascii_lowercase();
    [
        ("claude", "claude"),
        ("anthropic", "claude"),
        ("chatgpt", "openai"),
        ("openai", "openai"),
        ("langdock", "langdock"),
        ("cursor", "cursor"),
        ("python", "python"),
        ("node", "node"),
        ("curl", "curl"),
    ]
    .into_iter()
    .find(|(needle, _)| agent.contains(needle))
    .map_or("other", |(_, class)| class)
}

/// Token-bucket guard on the OAuth endpoints a stranger can reach, so a flood
/// cannot keep the process busy or be passed on to Entra by `/token`.
async fn oauth_rate_limit(
    State(bucket): State<Arc<rate_limit::TokenBucket>>,
    request: axum::extract::Request,
    next: middleware::Next,
) -> Response {
    match bucket.take() {
        Ok(()) => next.run(request).await,
        Err(retry_after) => {
            tracing::warn!(
                status = 429,
                method = auth::method_class(request.method()),
                path = request.uri().path(),
                reason = "oauth_rate_limit",
                retry_after_secs = retry_after.as_secs(),
                "rate limited an OAuth request"
            );
            let mut response = (
                StatusCode::TOO_MANY_REQUESTS,
                axum::Json(json!({
                    "error": "temporarily_unavailable",
                    "error_description": "too many OAuth requests; retry shortly",
                })),
            )
                .into_response();
            response.headers_mut().insert(
                header::RETRY_AFTER,
                HeaderValue::from_str(&retry_after.as_secs().max(1).to_string())
                    .unwrap_or_else(|_| HeaderValue::from_static("1")),
            );
            response
        }
    }
}

async fn health(State(cfg): State<Config>) -> Response {
    let mut response = (
        StatusCode::OK,
        axum::Json(json!({
            "ok": true,
            "service": SERVER_NAME,
            "resource": cfg.mcp_resource,
            "entraConfigured": cfg.client_id.is_some(),
            // Whether the allowlist is on, never who is on it. Configured and
            // enforced looks identical to configured and ignored from outside,
            // and this is the one observable that separates them.
            "subjectAllowlist": !cfg.allowed_subjects.is_empty(),
            // A boolean, like the allowlist: whether this mount writes on
            // somebody's behalf, without publishing whose.
            "delegateMode": cfg.delegate.is_some(),
            // Whether the SharePoint and OneDrive read tools are on, which is
            // also whether every sign-in asks for `Sites.Read.All`.
            "sharepoint": cfg.sharepoint,
            // Whether the owner mount can answer invitations, which is also
            // whether every sign-in asks for `Calendars.ReadWrite`.
            "eventResponses": cfg.event_responses,
            // Which opt-in families are on, each also a set of scopes every
            // sign-in asks for.
            "contacts": cfg.families.contacts,
            "tasks": cfg.families.tasks,
            "teamsWrite": cfg.families.teams_write,
            "meetings": cfg.families.meetings,
            "directory": cfg.families.directory,
            "mailboxSettings": cfg.families.mailbox_settings,
            "scheduling": cfg.families.scheduling,
            "rooms": cfg.families.rooms,
            "mailTriage": cfg.families.mail_triage,
            "search": cfg.families.search,
            "presence": cfg.families.presence,
            "filesWrite": cfg.families.files_write,
            "sharepointWrite": cfg.families.sharepoint_write,
            "planner": cfg.families.planner,
            "onenote": cfg.families.onenote,
            "selfWrites": cfg.families.self_writes,
            "profile": cfg.families.profile,
            // A boolean: an alias usually names a customer or a partner.
            // Signed-in users get the aliases from `list_tenants`.
            "guestTenants": !cfg.guest_tenants.is_empty(),
            "tenant": cfg.tenant_id,
        })),
    )
        .into_response();
    response
        .headers_mut()
        .insert(header::CACHE_CONTROL, HeaderValue::from_static("no-store"));
    response
}

#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
fn cors_layer(cfg: &Config) -> CorsLayer {
    let origins = cfg
        .allowed_origins
        .iter()
        .filter_map(|origin| HeaderValue::from_str(origin).ok())
        .collect::<Vec<_>>();
    CorsLayer::new()
        .allow_origin(AllowOrigin::list(origins))
        .allow_methods([Method::GET, Method::POST, Method::DELETE, Method::OPTIONS])
        .allow_headers([
            header::AUTHORIZATION,
            header::CONTENT_TYPE,
            header::ACCEPT,
            HeaderName::from_static("last-event-id"),
            HeaderName::from_static("mcp-session-id"),
            HeaderName::from_static("mcp-protocol-version"),
        ])
        .expose_headers([
            header::WWW_AUTHENTICATE,
            HeaderName::from_static("mcp-session-id"),
        ])
        .max_age(std::time::Duration::from_secs(24 * 60 * 60))
}

/// rmcp logs client info at INFO, and `rmcp::service` logs the full text of
/// tool errors at WARN.
const DEFAULT_LOG_FILTER: &str =
    "m365_mcp=info,tower_http=info,axum=info,rmcp=warn,rmcp::service=error,info";

fn init_tracing() {
    use tracing_subscriber::{EnvFilter, fmt, prelude::*};

    let filter =
        EnvFilter::try_from_default_env().unwrap_or_else(|_| EnvFilter::new(DEFAULT_LOG_FILTER));
    let registry = tracing_subscriber::registry().with(filter);
    if std::env::var(config::ENV_LOG_FORMAT).as_deref() == Ok("json") {
        registry.with(fmt::layer().json()).init();
    } else {
        registry.with(fmt::layer().compact()).init();
    }
}

#[allow(clippy::expect_used)]
async fn shutdown_signal() {
    use tokio::signal::unix::{SignalKind, signal};

    let mut terminate = signal(SignalKind::terminate()).expect("install SIGTERM handler");
    let mut interrupt = signal(SignalKind::interrupt()).expect("install SIGINT handler");
    tokio::select! {
        _ = terminate.recv() => info!("received SIGTERM"),
        _ = interrupt.recv() => info!("received SIGINT"),
    }
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]
mod tests {
    use std::net::SocketAddr;

    use axum::body::{Body, to_bytes};
    use axum::http::Request;
    use tower::ServiceExt;

    use super::*;

    /// **The production factory carries the delegate into every session.** The
    /// transport tests build their own service, so without this a factory that
    /// dropped `with_delegate` would leave them green and production listing
    /// no write tool, with the delegate's reads landing on her own `/me`.
    #[tokio::test]
    async fn a_taken_port_is_named_with_its_setting() {
        let taken = TcpListener::bind("127.0.0.1:0").await.unwrap();
        let address = taken.local_addr().unwrap();
        let error = listen(address, "SETTING").await.unwrap_err().to_string();
        assert_eq!(error, format!("cannot listen on {address} (SETTING)"));
    }

    #[test]
    fn the_factory_gives_every_session_the_delegate_and_its_tools() {
        let lena = vec!["lena.example@example.net".to_owned()];
        let both = vec![
            "jordan.example@example.net".to_owned(),
            "lena.example@example.net".to_owned(),
        ];
        let delegate =
            crate::config::Delegate::new("jordan.example@example.net", &lena, &both).unwrap();
        let make = service_factory(build_service(
            GraphClient::new(),
            Some(delegate.clone()),
            false,
            false,
            config::Families::default(),
        ));
        for service in [make().unwrap(), make().unwrap()] {
            assert_eq!(service.delegate.as_ref(), Some(&delegate));
            let instructions = rmcp::ServerHandler::get_info(&service)
                .instructions
                .unwrap_or_default();
            assert!(instructions.contains("delegate mode"), "{instructions}");
        }
        let owner = service_factory(build_service(
            GraphClient::new(),
            None,
            false,
            false,
            config::Families::default(),
        ))()
        .unwrap();
        assert!(owner.delegate.is_none());
    }

    /// A reconnect is a new session, and the handle it carries must still
    /// resolve: the factory hands every session the same store.
    #[test]
    fn every_session_the_factory_makes_shares_one_cursor_store() {
        let make = service_factory(build_service(
            GraphClient::new(),
            None,
            false,
            false,
            config::Families::default(),
        ));
        let (first, second) = (make().unwrap(), make().unwrap());
        let binding = cursor::Binding {
            tool: "list_chats",
            scope: Vec::new(),
            subject: Some("tenant/alice".to_owned()),
            window: String::new(),
        };
        let handle = first.cursors().issue(
            "https://graph.microsoft.com/v1.0/chats?$skiptoken=x".to_owned(),
            binding.clone(),
        );
        assert!(second.cursors().resolve(&handle, &binding).is_ok());
        // A second factory is a second process's worth of state.
        let other = service_factory(build_service(
            GraphClient::new(),
            None,
            false,
            false,
            config::Families::default(),
        ))()
        .unwrap();
        assert!(other.cursors().resolve(&handle, &binding).is_err());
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

    #[tokio::test]
    async fn sigterm_ends_the_server_even_with_an_open_stream() {
        let listener = TcpListener::bind("127.0.0.1:0").await.unwrap();
        let url = format!("http://{}/", listener.local_addr().unwrap());
        let app = Router::new().route(
            "/",
            get(|| async {
                Body::from_stream(futures::stream::pending::<Result<Vec<u8>, std::io::Error>>())
            }),
        );
        let server = tokio::spawn(serve(listener, app));
        let _open = reqwest::get(url).await.unwrap();
        std::process::Command::new("kill")
            .args(["-TERM", &std::process::id().to_string()])
            .status()
            .unwrap();
        tokio::time::timeout(SHUTDOWN_DRAIN + Duration::from_secs(5), server)
            .await
            .expect("the open stream kept the server running")
            .unwrap()
            .unwrap();
    }

    /// The bucket itself is unit-tested in `rate_limit`; this proves the
    /// wiring — that `/register` is actually behind it, and that
    /// `/oauth/callback` deliberately is not.
    #[tokio::test]
    // `from_hours` is newer than Rust 1.93; the interval only has to outlast
    // the test.
    #[allow(unknown_lints, clippy::duration_suboptimal_units)]
    async fn the_oauth_surface_is_rate_limited_but_the_callback_is_not() {
        let mut cfg = config(Some("entra-app-id"));
        cfg.oauth_rate_limit_burst = 1;
        cfg.oauth_rate_limit_replenish = Duration::from_secs(3600);
        let app = build_app(cfg).unwrap();

        let register = || {
            Request::builder()
                .method(Method::POST)
                .uri("/register")
                .header(header::CONTENT_TYPE, "application/json")
                .body(Body::from(
                    r#"{"redirect_uris":["https://claude.ai/api/mcp/auth_callback"]}"#,
                ))
                .unwrap()
        };
        let first = app.clone().oneshot(register()).await.unwrap();
        assert_eq!(first.status(), StatusCode::CREATED);

        let second = app.clone().oneshot(register()).await.unwrap();
        assert_eq!(second.status(), StatusCode::TOO_MANY_REQUESTS);
        assert!(
            second.headers().contains_key(header::RETRY_AFTER),
            "429 must tell the client when to come back"
        );

        // Entra completing a sign-in the user already passed must never be
        // dropped: they would be stranded holding a code they cannot exchange.
        let callback = app
            .clone()
            .oneshot(
                Request::builder()
                    .uri("/oauth/callback?state=nonexistent")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_ne!(
            callback.status(),
            StatusCode::TOO_MANY_REQUESTS,
            "the callback must not sit behind the limiter"
        );
    }

    #[tokio::test]
    async fn missing_client_id_keeps_health_public_and_authorize_unavailable() {
        let app = build_app(config(None)).unwrap();
        let health_response = app
            .clone()
            .oneshot(
                Request::builder()
                    .uri("/health")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(health_response.status(), StatusCode::OK);
        let body = to_bytes(health_response.into_body(), 4096).await.unwrap();
        let body: serde_json::Value = serde_json::from_slice(&body).unwrap();
        assert_eq!(body["entraConfigured"], false);
        assert_eq!(body["resource"], "https://m365-mcp.example.net/mcp");

        let authorize_response = app
            .oneshot(
                Request::builder()
                    .uri("/authorize?redirect_uri=cursor%3A%2F%2Fanysphere.cursor-mcp%2Foauth%2Fcallback")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(authorize_response.status(), StatusCode::SERVICE_UNAVAILABLE);
    }

    #[tokio::test]
    async fn health_does_not_name_the_guest_tenants() {
        let mut cfg = config(None);
        cfg.guest_tenants = vec![config::GuestTenant {
            alias: "fabrikam".to_owned(),
            id: "00000003-0000-4000-8000-000000000003".to_owned(),
        }];
        let response = build_app(cfg)
            .unwrap()
            .oneshot(
                Request::builder()
                    .uri("/health")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        let body = to_bytes(response.into_body(), 4096).await.unwrap();
        let body: serde_json::Value = serde_json::from_slice(&body).unwrap();
        assert_eq!(body["guestTenants"], true);
        assert!(!body.to_string().contains("fabrikam"), "{body}");
    }

    #[tokio::test]
    async fn a_foreign_origin_is_refused_by_the_transport() {
        let cfg = config(None);
        let graph = GraphClient::new();
        let service = StreamableHttpService::new(
            move || Ok(M365McpService::new(graph.clone())),
            Arc::new(session::CappedSessionManager::new()),
            StreamableHttpServerConfig::default()
                .with_allowed_hosts(cfg.allowed_hosts.clone())
                .with_allowed_origins(transport_origins(&cfg)),
        );
        let app = Router::new().nest_service("/mcp", service);
        let post = |origin: &'static str| {
            Request::builder()
                .method(Method::POST)
                .uri("/mcp")
                .header(header::HOST, "m365-mcp.example.net")
                .header(header::ORIGIN, origin)
                .header(header::CONTENT_TYPE, "application/json")
                .header(header::ACCEPT, "application/json, text/event-stream")
                .body(Body::from(
                    json!({"jsonrpc":"2.0","id":1,"method":"tools/list"}).to_string(),
                ))
                .unwrap()
        };
        let rejected = app
            .clone()
            .oneshot(post("https://attacker.example"))
            .await
            .unwrap();
        assert_eq!(rejected.status(), StatusCode::FORBIDDEN);

        // A known browser client and a local one on any port are not caught by
        // the same check.
        for origin in ["https://claude.ai", "http://localhost:6274"] {
            let allowed = app.clone().oneshot(post(origin)).await.unwrap();
            assert_ne!(allowed.status(), StatusCode::FORBIDDEN, "{origin}");
        }
    }

    /// Captures what the process logs, so a test can assert that it said
    /// something rather than only that it returned the right status.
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

    impl Captured {
        fn text(&self) -> String {
            String::from_utf8_lossy(&self.0.lock().unwrap()).into_owned()
        }
    }

    /// A refused bearer logs its reason.
    #[tokio::test]
    async fn a_rejected_bearer_says_why_in_the_log() {
        let captured = Captured::default();
        let subscriber = tracing_subscriber::fmt()
            .with_writer(captured.clone())
            .with_max_level(tracing::Level::WARN)
            .without_time()
            .finish();

        let response = tracing::subscriber::with_default(subscriber, || {
            futures::executor::block_on(
                build_app(config(Some("11111111-2222-3333-4444-555555555555")))
                    .unwrap()
                    .oneshot(
                        Request::builder()
                            .method(Method::POST)
                            .uri("/mcp")
                            .header(header::HOST, "localhost")
                            .header(header::CONTENT_TYPE, "application/json")
                            .header(header::AUTHORIZATION, "Bearer not-a-jwt")
                            .body(Body::from(
                                r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                            ))
                            .unwrap(),
                    ),
            )
        })
        .unwrap();

        assert_eq!(response.status(), StatusCode::UNAUTHORIZED);
        let logged = captured.text();
        assert!(
            logged.contains("bearer rejected"),
            "a rejected bearer must leave a trace; log was: {logged:?}"
        );
        assert!(
            logged.contains("not a well-formed JWT"),
            "the trace must name which check refused it, not merely that one did; \
             log was: {logged:?}"
        );
    }

    /// **Nothing a caller sends reaches the log.** Sentinel values in the
    /// Authorization header, Cookie, User-Agent, Origin, query strings, a
    /// form body and redirect URIs go through the whole app; none may appear
    /// in what it logs, at any level, while each rejection still leaves its
    /// fixed-field WARN line.
    ///
    /// Other tests run in parallel on other threads with no subscriber. With
    /// exactly one live dispatcher, tracing-core registers a call site using
    /// only the registering thread's default, so a site first hit elsewhere
    /// stays disabled for this capture; a second live dispatcher makes it
    /// consult all of them.
    #[tokio::test]
    #[allow(clippy::too_many_lines)]
    async fn rejections_are_logged_without_anything_the_caller_sent() {
        const AUTH: &str = "SENTINEL-AUTH-7f3a91";
        const COOKIE: &str = "SENTINEL-COOKIE-52be0c";
        const AGENT: &str = "SENTINEL-AGENT-0d4c77";
        const ORIGIN: &str = "https://sentinel-origin-1b9e.example";
        const QUERY: &str = "SENTINEL-QUERY-a8e112";
        const BODY: &str = "SENTINEL-BODY-c61f05";
        const REDIRECT: &str = "sentinel-redirect-93d2e4";
        const RESOURCE: &str = "sentinel-resource-4c0a7d";

        let captured = Captured::default();
        let _second = tracing::Dispatch::new(tracing::subscriber::NoSubscriber::default());
        let subscriber = tracing_subscriber::fmt()
            .with_writer(captured.clone())
            .with_ansi(false)
            .with_env_filter(tracing_subscriber::EnvFilter::new(
                "m365_mcp=trace,tower_http=trace,info",
            ))
            .without_time()
            .finish();
        let _guard = tracing::subscriber::set_default(subscriber);

        let app = build_app(config(Some("11111111-2222-3333-4444-555555555555"))).unwrap();
        let send = |request: Request<Body>| app.clone().oneshot(request);
        let noisy = |builder: axum::http::request::Builder| {
            builder
                .header(header::HOST, "localhost")
                .header(header::COOKIE, format!("session={COOKIE}"))
                .header(header::USER_AGENT, AGENT)
        };

        let bad_bearer = send(
            noisy(
                Request::builder()
                    .method(Method::POST)
                    .uri(format!("/mcp?code={QUERY}")),
            )
            .header(header::AUTHORIZATION, format!("Bearer {AUTH}"))
            .header(header::CONTENT_TYPE, "application/json")
            .body(Body::from(format!(
                r#"{{"jsonrpc":"2.0","id":1,"method":"{BODY}"}}"#
            )))
            .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(bad_bearer.status(), StatusCode::UNAUTHORIZED);

        let no_bearer = send(
            noisy(Request::builder().method(Method::POST).uri("/mcp"))
                .header(header::ORIGIN, ORIGIN)
                .header(header::CONTENT_TYPE, "application/json")
                .body(Body::from(
                    r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                ))
                .unwrap(),
        )
        .await
        .unwrap();
        assert!(no_bearer.status().is_client_error());

        let authorize = send(
            noisy(Request::builder().uri(format!(
                "/authorize?response_type=code&state={QUERY}&redirect_uri=https%3A%2F%2F{REDIRECT}.example%2Fcb"
            )))
            .body(Body::empty())
            .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(authorize.status(), StatusCode::BAD_REQUEST);

        let resource = send(
            noisy(Request::builder().uri(format!(
                "/authorize?response_type=code&redirect_uri=https%3A%2F%2Fclaude.ai%2Fapi%2Fmcp%2Fauth_callback&resource=https%3A%2F%2F{RESOURCE}.example%2Fmcp"
            )))
            .body(Body::empty())
            .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(resource.status(), StatusCode::BAD_REQUEST);

        let token = send(
            noisy(Request::builder().method(Method::POST).uri("/token"))
                .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded")
                .body(Body::from(format!(
                    "grant_type=authorization_code&code={BODY}&redirect_uri=https%3A%2F%2F{REDIRECT}.example%2Fcb"
                )))
                .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(token.status(), StatusCode::BAD_REQUEST);

        let grant = send(
            noisy(Request::builder().method(Method::POST).uri("/token"))
                .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded")
                .body(Body::from(format!("grant_type={BODY}")))
                .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(grant.status(), StatusCode::BAD_REQUEST);

        let register = send(
            noisy(Request::builder().method(Method::POST).uri("/register"))
                .header(header::CONTENT_TYPE, "application/json")
                .body(Body::from(format!(
                    r#"{{"redirect_uris":["https://{REDIRECT}.example/cb"],"client_name":"{BODY}"}}"#
                )))
                .unwrap(),
        )
        .await
        .unwrap();
        assert_eq!(register.status(), StatusCode::BAD_REQUEST);

        let logged = captured.text();
        for sentinel in [AUTH, COOKIE, AGENT, ORIGIN, QUERY, BODY, REDIRECT, RESOURCE] {
            assert!(
                !logged.contains(sentinel),
                "{sentinel} reached the log:\n{logged}"
            );
        }
        let warn_with = |needles: &[&str]| {
            logged
                .lines()
                .any(|line| line.contains("WARN") && needles.iter().all(|n| line.contains(n)))
        };
        assert!(
            warn_with(&["bearer rejected", "status=401", "not a well-formed JWT"]),
            "{logged}"
        );
        assert!(
            warn_with(&["bearer rejected", "status=401", "no bearer"]),
            "{logged}"
        );
        assert!(
            warn_with(&["rejected redirect_uri", "redirect_uri_not_allowlisted"]),
            "{logged}"
        );
        assert!(
            warn_with(&["rejected resource indicator", "resource_mismatch"]),
            "{logged}"
        );
    }

    /// The delegate twin of the exact challenge below, through `build_app`,
    /// so a delegate mount that still named the owner's scopes in its 401
    /// (sending the delegate's client to consent to the wrong set) reds here rather
    /// than only in a helper test. The discovery document is read too.
    #[tokio::test]
    async fn a_delegate_mount_challenges_and_advertises_the_delegate_scopes() {
        // The shared shape: one endpoint, both users on
        // the allowlist, the delegate the only actor.
        let mut cfg = config(Some("c"));
        let lena = vec!["lena.example@example.net".to_owned()];
        let both = vec![
            "jordan.example@example.net".to_owned(),
            "lena.example@example.net".to_owned(),
        ];
        cfg.allowed_subjects.clone_from(&both);
        cfg.delegate =
            Some(crate::config::Delegate::new("jordan.example@example.net", &lena, &both).unwrap());
        let app = build_app(cfg).unwrap();
        let response = app
            .clone()
            .oneshot(
                Request::builder()
                    .method(Method::POST)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::CONTENT_TYPE, "application/json")
                    .body(Body::from(
                        r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                    ))
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::UNAUTHORIZED);
        assert_eq!(
            response.headers().get(header::WWW_AUTHENTICATE),
            Some(&HeaderValue::from_static(
                "Bearer resource_metadata=\"https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp\", scope=\"User.Read Mail.Read Calendars.Read Chat.Read Team.ReadBasic.All Channel.ReadBasic.All Mail.ReadWrite.Shared Mail.Send.Shared Calendars.ReadWrite.Shared\""
            ))
        );
        let metadata = app
            .oneshot(
                Request::builder()
                    .uri("/.well-known/oauth-protected-resource/mcp")
                    .header(header::HOST, "localhost")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        let body = axum::body::to_bytes(metadata.into_body(), 64 * 1024)
            .await
            .unwrap();
        let document: serde_json::Value = serde_json::from_slice(&body).unwrap();
        assert_eq!(
            document["scopes_supported"],
            json!([
                "openid",
                "offline_access",
                "User.Read",
                "Mail.Read",
                "Calendars.Read",
                "Chat.Read",
                "Team.ReadBasic.All",
                "Channel.ReadBasic.All",
                "Mail.ReadWrite.Shared",
                "Mail.Send.Shared",
                "Calendars.ReadWrite.Shared"
            ])
        );
    }

    /// **The production wiring carries the SharePoint switch**: the challenge,
    /// the discovery document and `/health` all say `Sites.Read.All`, so a
    /// mount that lost the switch on the way to the service (and so lists no
    /// SharePoint tool) cannot still ask every user to consent to it, and the
    /// other way round.
    #[tokio::test]
    async fn a_sharepoint_mount_challenges_advertises_and_reports_the_one_added_scope() {
        let mut cfg = config(Some("c"));
        cfg.sharepoint = true;
        let app = build_app(cfg).unwrap();
        let response = app
            .clone()
            .oneshot(
                Request::builder()
                    .method(Method::POST)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::CONTENT_TYPE, "application/json")
                    .body(Body::from(
                        r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                    ))
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::UNAUTHORIZED);
        assert_eq!(
            response.headers().get(header::WWW_AUTHENTICATE),
            Some(&HeaderValue::from_static(
                "Bearer resource_metadata=\"https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp\", scope=\"User.Read Mail.Read Calendars.Read Chat.Read Team.ReadBasic.All Channel.ReadBasic.All Sites.Read.All\""
            ))
        );
        for (uri, check) in [
            (
                "/.well-known/oauth-protected-resource/mcp",
                "scopes_supported",
            ),
            ("/health", "sharepoint"),
        ] {
            let response = app
                .clone()
                .oneshot(
                    Request::builder()
                        .uri(uri)
                        .header(header::HOST, "localhost")
                        .body(Body::empty())
                        .unwrap(),
                )
                .await
                .unwrap();
            let body = axum::body::to_bytes(response.into_body(), 64 * 1024)
                .await
                .unwrap();
            let document: serde_json::Value = serde_json::from_slice(&body).unwrap();
            if check == "sharepoint" {
                assert_eq!(document["sharepoint"], json!(true), "{document}");
            } else {
                assert!(
                    document[check]
                        .as_array()
                        .unwrap()
                        .contains(&json!("Sites.Read.All")),
                    "{document}"
                );
            }
        }
    }

    /// The factory hands every session the SharePoint tools when the switch
    /// is on, and none when it is off, with or without a delegate.
    #[test]
    fn the_factory_gives_every_session_the_sharepoint_tools_only_when_switched_on() {
        let lena = vec!["lena.example@example.net".to_owned()];
        let delegate =
            crate::config::Delegate::new("jordan.example@example.net", &lena, &lena).unwrap();
        for delegate in [None, Some(delegate)] {
            for sharepoint in [false, true] {
                let service = service_factory(build_service(
                    GraphClient::new(),
                    delegate.clone(),
                    sharepoint,
                    false,
                    config::Families::default(),
                ))()
                .unwrap();
                assert_eq!(service.sharepoint(), sharepoint);
                let listed = rmcp::ServerHandler::get_tool(&service, "sharepoint_drive_delta");
                assert_eq!(listed.is_some(), sharepoint, "{delegate:?} {sharepoint}");
                assert_eq!(
                    rmcp::ServerHandler::get_tool(&service, "send_mail_on_behalf").is_some(),
                    delegate.is_some(),
                    "turning SharePoint on must not drop the delegate tools"
                );
            }
        }
    }

    /// **The production wiring carries the event-responses switch**: on, the
    /// challenge asks for `Calendars.ReadWrite`, `/health` says so, and the
    /// factory lists `respond_to_event`; off, none of the three.
    #[tokio::test]
    async fn an_event_responses_mount_challenges_reports_and_lists_the_one_write_tool() {
        for on in [false, true] {
            let mut cfg = config(Some("c"));
            cfg.event_responses = on;
            let app = build_app(cfg).unwrap();
            let response = app
                .clone()
                .oneshot(
                    Request::builder()
                        .method(Method::POST)
                        .uri("/mcp")
                        .header(header::HOST, "localhost")
                        .header(header::CONTENT_TYPE, "application/json")
                        .body(Body::from(
                            r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                        ))
                        .unwrap(),
                )
                .await
                .unwrap();
            let challenge = response
                .headers()
                .get(header::WWW_AUTHENTICATE)
                .unwrap()
                .to_str()
                .unwrap()
                .to_owned();
            assert_eq!(challenge.contains("Calendars.ReadWrite"), on, "{challenge}");
            let response = app
                .oneshot(
                    Request::builder()
                        .uri("/health")
                        .header(header::HOST, "localhost")
                        .body(Body::empty())
                        .unwrap(),
                )
                .await
                .unwrap();
            let body = axum::body::to_bytes(response.into_body(), 64 * 1024)
                .await
                .unwrap();
            let document: serde_json::Value = serde_json::from_slice(&body).unwrap();
            assert_eq!(document["eventResponses"], json!(on), "{document}");
            let service = service_factory(build_service(
                GraphClient::new(),
                None,
                false,
                on,
                config::Families::default(),
            ))()
            .unwrap();
            assert_eq!(
                rmcp::ServerHandler::get_tool(&service, "respond_to_event").is_some(),
                on
            );
            assert!(rmcp::ServerHandler::get_tool(&service, "send_mail_on_behalf").is_none());
        }
    }

    #[tokio::test]
    async fn unauthenticated_mcp_has_exact_discovery_challenge() {
        let response = build_app(config(None))
            .unwrap()
            .oneshot(
                Request::builder()
                    .method(Method::POST)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::CONTENT_TYPE, "application/json")
                    .body(Body::from(
                        r#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}"#,
                    ))
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::UNAUTHORIZED);
        assert_eq!(
            response.headers().get(header::WWW_AUTHENTICATE),
            Some(&HeaderValue::from_static(
                "Bearer resource_metadata=\"https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp\", scope=\"User.Read Mail.Read Calendars.Read Chat.Read Team.ReadBasic.All Channel.ReadBasic.All\""
            ))
        );
    }

    /// Tool errors quote the caller's input. The second dispatcher is needed
    /// for the reason given at `rejections_are_logged_without_anything_the_caller_sent`.
    #[tokio::test]
    async fn the_default_filter_keeps_tool_errors_and_client_names_out_of_the_log() {
        const SENTINEL: &str = "sentinel@example.net";
        let captured = Captured::default();
        let _second = tracing::Dispatch::new(tracing::subscriber::NoSubscriber::default());
        let subscriber = tracing_subscriber::fmt()
            .with_writer(captured.clone())
            .with_env_filter(tracing_subscriber::EnvFilter::new(DEFAULT_LOG_FILTER))
            .finish();
        let _guard = tracing::subscriber::set_default(subscriber);

        let service = StreamableHttpService::new(
            || Ok(M365McpService::new(GraphClient::new())),
            Arc::new(session::CappedSessionManager::new()),
            StreamableHttpServerConfig::default(),
        );
        let app = Router::new().nest_service("/mcp", service);
        let mut session = None;
        let mut answer = String::new();
        for message in [
            json!({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": SENTINEL, "version": "1"}
            }}),
            json!({"jsonrpc": "2.0", "method": "notifications/initialized"}),
            json!({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {
                "name": "list_chats", "arguments": {"top": SENTINEL}
            }}),
        ] {
            let mut request = Request::builder()
                .method(Method::POST)
                .uri("/mcp")
                .header(header::HOST, "localhost")
                .header(header::CONTENT_TYPE, "application/json")
                .header(header::ACCEPT, "application/json, text/event-stream");
            if let Some(id) = session.clone() {
                request = request.header("mcp-session-id", id);
            }
            let response = app
                .clone()
                .oneshot(request.body(Body::from(message.to_string())).unwrap())
                .await
                .unwrap();
            session = session.or_else(|| response.headers().get("mcp-session-id").cloned());
            let bytes = to_bytes(response.into_body(), 64 * 1024).await.unwrap();
            answer = String::from_utf8_lossy(&bytes).into_owned();
        }

        assert!(answer.contains(SENTINEL), "the tool must fail: {answer}");
        let logged = captured.text();
        assert!(!logged.contains(SENTINEL), "{logged}");
    }

    #[tokio::test]
    async fn initialize_creates_a_durable_session_id() {
        let graph = GraphClient::new();
        let service = StreamableHttpService::new(
            move || Ok(M365McpService::new(graph.clone())),
            Arc::new(session::CappedSessionManager::new()),
            StreamableHttpServerConfig::default(),
        );
        let app = Router::new().nest_service("/mcp", service);
        let initialize = json!({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "test-client", "version": "1.0.0"}
            }
        });
        let response = app
            .clone()
            .oneshot(
                Request::builder()
                    .method(Method::POST)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::CONTENT_TYPE, "application/json")
                    .header(header::ACCEPT, "application/json, text/event-stream")
                    .body(Body::from(initialize.to_string()))
                    .unwrap(),
            )
            .await
            .unwrap();
        let session_id = response.headers().get("mcp-session-id").cloned();
        if response.status() != StatusCode::OK {
            let status = response.status();
            let body = to_bytes(response.into_body(), 4096).await.unwrap();
            panic!(
                "initialize returned {status}: {}",
                String::from_utf8_lossy(&body)
            );
        }
        let session_id = session_id.expect("initialize must create a session id");

        let response = app
            .oneshot(
                Request::builder()
                    .method(Method::POST)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::CONTENT_TYPE, "application/json")
                    .header(header::ACCEPT, "application/json, text/event-stream")
                    .header("mcp-session-id", session_id)
                    .header("mcp-protocol-version", "2025-06-18")
                    .body(Body::from(
                        json!({"jsonrpc":"2.0","id":2,"method":"tools/list"}).to_string(),
                    ))
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::OK);
    }
}
