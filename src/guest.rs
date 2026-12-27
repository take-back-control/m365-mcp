//! Guest tenants on the **one** endpoint: the file and SharePoint tools take
//! an optional `tenant` argument, and a call naming a guest tenant runs with a
//! Graph token that tenant issued to the same signed-in user.
//!
//! **How the token is obtained.** Entra documents refresh tokens as bound to
//! a user and a client and *not* to a tenant, so the home refresh token the
//! OAuth proxy relays to the MCP client can be redeemed at the guest tenant's
//! authority once this app is consented there. The proxy therefore keeps the
//! newest home refresh token it relays, **in memory only**, keyed by a digest
//! of the home `tid/sub` (the same pair the bearer's identity carries), and
//! [`GuestTokens::access_token`] redeems it at
//! `login.microsoftonline.com/{guest}/oauth2/v2.0/token` for the guest scopes,
//! caching the guest access token and keeping the guest refresh token Entra
//! returns. A restart forgets every one of them; the client's next refresh
//! (within about an hour) repopulates the home one.
//!
//! **When the guest tenant needs more than a refresh** (its admin has not
//! consented, or its Conditional Access wants MFA in its own tenant), the tool
//! error carries the admin-consent URL and a one-time connect link,
//! `/oauth/guest?ticket=…`, that runs an interactive sign-in against the guest
//! authority through the existing `/oauth/callback`. The callback keeps the
//! guest refresh token only for the subject that asked for the ticket, and only
//! if the token's tenant is the one asked for, its `idp` is the home tenant and
//! its address is the asker's: a ticket opened by somebody else binds nothing.
//!
//! Nothing here is ever logged, emitted or written to disk, and a guest token is
//! only ever handed to the Graph client.

use std::collections::HashMap;
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

use axum::extract::{RawQuery, State};
use axum::http::StatusCode;
use axum::response::{IntoResponse, Redirect, Response};
use base64::Engine;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use rand::RngCore;
use rmcp::handler::server::router::tool::ToolRouter;
use rmcp::handler::server::wrapper::Parameters;
use rmcp::model::{CallToolResponse, CallToolResult};
use rmcp::service::{RequestContext, RoleServer};
use rmcp::{ErrorData, schemars, tool, tool_router};
use serde::Deserialize;
use serde_json::{Map, Value, json};
use sha2::{Digest, Sha256};
use tracing::warn;

use crate::auth::{AccessToken, EntraIdentity};
use crate::config::{Config, Families, GuestTenant};
use crate::mcp::{M365McpService, structured};

/// How long a captured home refresh token is kept after it was last relayed.
/// The client refreshes about hourly while it is in use, so a day covers a
/// working day of idle time and still forgets a client nobody uses.
#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
const HOME_REFRESH_TTL: Duration = Duration::from_secs(24 * 60 * 60);
/// How long a guest refresh token is kept: one obtained interactively cost a
/// sign-in, so it outlives the home one; memory only, so a restart still
/// forgets it.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
const GUEST_REFRESH_TTL: Duration = Duration::from_secs(14 * 24 * 60 * 60);
/// A guest access token is not used in its last five minutes.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
const ACCESS_MARGIN: Duration = Duration::from_secs(5 * 60);
/// A connect link, and the sign-in it starts, last this long.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
const TICKET_TTL: Duration = Duration::from_secs(15 * 60);
/// Bound on every map here, so nothing grows with traffic.
const CAP: usize = 1024;

/// What a call names when it means the home tenant.
pub const HOME: &str = "home";

/// The Graph application id, the `aud` of a v1 Graph token.
const GRAPH_APP_ID: &str = "00000003-0000-0000-c000-000000000000";

/// The argument description every guest-capable tool advertises.
const TENANT_HELP: &str = "Optional. Which tenant to work in: `home` (the default) or one of \
     the guest tenants configured on this server, by alias. A guest tenant is reached with the \
     signed-in user's own guest access there; list_tenants lists them.";

/// The identity of the signed-in user in a request, as handles bind it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct GuestScope {
    pub alias: String,
    pub tenant_id: String,
}

/// A secret with a timestamp. **No `Debug`**, so no future `{:?}` can print it.
struct Held {
    token: String,
    at: Instant,
}

struct Access {
    token: String,
    expires: Instant,
}

struct Ticket {
    key: String,
    username: String,
    tenant: GuestTenant,
    created: Instant,
}

struct Pending {
    key: String,
    username: String,
    tenant: GuestTenant,
    verifier: String,
    created: Instant,
}

/// What the last attempt for a subject in a tenant learned.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Known {
    Connected,
    ConsentRequired,
    InteractionRequired,
    NotAGuest,
}

/// Every way a guest call can fail before Graph is asked anything.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum GuestError {
    UnknownTenant(String),
    NoIdentity,
    NoHomeRefresh,
    RefreshExpired,
    ConsentRequired {
        consent_url: String,
        connect_url: Option<String>,
    },
    InteractionRequired {
        connect_url: Option<String>,
    },
    NotAGuest,
    WrongTenant,
    NoOneDrive(String),
    Upstream {
        code: String,
        aadsts: String,
    },
    Unavailable,
}

impl GuestError {
    pub fn into_error(self, alias: &str) -> ErrorData {
        let message = match self {
            Self::UnknownTenant(name) => format!(
                "`{name}` is not a tenant this server is configured for; call list_tenants for \
                 the aliases, or omit tenant for the home tenant"
            ),
            Self::NoIdentity => {
                "the request carries no signed-in identity, so no guest token can be chosen"
                    .to_owned()
            }
            Self::NoHomeRefresh => format!(
                "tenant {alias}: this server has not relayed a sign-in or token refresh for you \
                 since it last started, so it holds nothing to redeem at {alias}. Your AI client \
                 refreshes its token within about an hour; reconnect the connector to do it now, \
                 then call again"
            ),
            Self::RefreshExpired => format!(
                "tenant {alias}: the sign-in this server held for you has expired or was revoked. \
                 Reconnect the connector in your AI client, then call again"
            ),
            Self::ConsentRequired {
                consent_url,
                connect_url,
            } => format!(
                "tenant {alias}: this app is not consented there yet. An administrator of that \
                 tenant opens {consent_url} and accepts once{}",
                connect_url.map_or_else(String::new, |url| format!(
                    "; if your own consent is allowed there, opening {url} and signing in also \
                     works"
                ))
            ),
            Self::InteractionRequired { connect_url } => format!(
                "tenant {alias}: that tenant wants you to sign in there yourself (multi-factor \
                 authentication or a Conditional Access policy). {}",
                connect_url.map_or_else(
                    || "Reconnect the connector and call again".to_owned(),
                    |url| format!(
                        "Open {url} in a browser, sign in, then call again; the link works once, \
                         for 15 minutes, and only for you"
                    )
                )
            ),
            Self::NotAGuest => format!(
                "tenant {alias}: Entra says you are not a user of that tenant (no guest account \
                 there, or it was removed)"
            ),
            Self::WrongTenant => format!(
                "tenant {alias}: Entra returned a token for a different tenant than asked for; \
                 nothing was used"
            ),
            Self::NoOneDrive(tool) => format!(
                "tenant {alias}: a guest has no OneDrive of their own in another tenant, so \
                 {tool} without a drive_id has nothing to address there. Pass the drive_id of a \
                 library you can open (sharepoint_list_drives on its site), or omit tenant"
            ),
            Self::Upstream { code, aadsts } => {
                format!("tenant {alias}: Entra refused the token request ({code}, {aadsts})")
            }
            Self::Unavailable => format!(
                "tenant {alias}: Entra did not answer the token request; nothing was sent to \
                 Graph. Try again shortly"
            ),
        };
        ErrorData::invalid_request(message, None)
    }
}

/// The claims this module reads from a token Entra just issued to it.
#[derive(Debug, Default, Deserialize)]
struct Claims {
    #[serde(default)]
    tid: String,
    #[serde(default)]
    sub: String,
    #[serde(default)]
    aud: Value,
    #[serde(default)]
    idp: Option<String>,
    #[serde(default)]
    upn: Option<String>,
    #[serde(default)]
    unique_name: Option<String>,
    #[serde(default)]
    preferred_username: Option<String>,
    #[serde(default)]
    email: Option<String>,
}

impl Claims {
    /// Decoded without a signature check, which is sound only for a token
    /// Entra handed to this server over TLS in answer to its own request.
    fn of(token: &str) -> Option<Self> {
        let payload = token.split('.').nth(1)?;
        serde_json::from_slice(&URL_SAFE_NO_PAD.decode(payload).ok()?).ok()
    }

    fn addresses(&self) -> impl Iterator<Item = String> + '_ {
        [
            self.upn.as_deref(),
            self.unique_name.as_deref(),
            self.preferred_username.as_deref(),
            self.email.as_deref(),
        ]
        .into_iter()
        .flatten()
        .map(|value| value.trim().to_lowercase())
    }

    fn is_graph(&self) -> bool {
        let one = |value: &str| {
            value.eq_ignore_ascii_case(GRAPH_APP_ID)
                || value
                    .trim_end_matches('/')
                    .eq_ignore_ascii_case("https://graph.microsoft.com")
        };
        match &self.aud {
            Value::String(aud) => one(aud),
            Value::Array(auds) => auds.iter().filter_map(Value::as_str).any(one),
            _ => false,
        }
    }
}

/// The key every guest map uses for a signed-in user: a digest of the home
/// `tid/sub`, so no map holds an identifier in the clear either.
pub fn subject_key(tenant_id: &str, subject: &str) -> String {
    hex::encode(Sha256::digest(
        format!("{}/{subject}", tenant_id.to_ascii_lowercase()).as_bytes(),
    ))
}

fn random_hex() -> String {
    let mut bytes = [0_u8; 24];
    rand::thread_rng().fill_bytes(&mut bytes);
    hex::encode(bytes)
}

fn pkce_pair() -> (String, String) {
    let mut bytes = [0_u8; 32];
    rand::thread_rng().fill_bytes(&mut bytes);
    let verifier = URL_SAFE_NO_PAD.encode(bytes);
    let challenge = URL_SAFE_NO_PAD.encode(Sha256::digest(verifier.as_bytes()));
    (verifier, challenge)
}

/// Inserts after dropping expired entries, and the oldest when still full.
fn bounded_insert<K, V>(
    map: &mut HashMap<K, V>,
    key: K,
    value: V,
    age: impl Fn(&V) -> Instant,
    ttl: Duration,
) where
    K: std::hash::Hash + Eq + Clone,
{
    let now = Instant::now();
    map.retain(|_, held| now.duration_since(age(held)) < ttl);
    if map.len() >= CAP
        && let Some(oldest) = map
            .iter()
            .min_by_key(|(_, held)| age(held))
            .map(|(key, _)| key.clone())
    {
        map.remove(&oldest);
    }
    map.insert(key, value);
}

/// The guest-tenant token service. Cheap to clone; one per process, shared by
/// the OAuth proxy (which feeds it) and the MCP service (which uses it).
#[derive(Clone)]
pub struct GuestTokens {
    inner: Arc<Inner>,
}

impl std::fmt::Debug for GuestTokens {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("GuestTokens")
            .field("tenants", &self.inner.tenants.len())
            .finish_non_exhaustive()
    }
}

struct Inner {
    client_id: String,
    client_secret: Option<String>,
    /// `https://login.microsoftonline.com`, taken from the configured token
    /// URL so a test can point it at a stub and production never names another
    /// host.
    login_base: String,
    home_tenant: String,
    callback_url: String,
    resource_url: String,
    allowed_subjects: Vec<String>,
    tenants: Vec<GuestTenant>,
    scopes: Vec<String>,
    http: reqwest::Client,
    home_refresh: Mutex<HashMap<String, Held>>,
    guest_refresh: Mutex<HashMap<(String, String), Held>>,
    access: Mutex<HashMap<(String, String), Access>>,
    tickets: Mutex<HashMap<String, Ticket>>,
    pending: Mutex<HashMap<String, Pending>>,
    known: Mutex<HashMap<(String, String), (Known, Instant)>>,
}

/// The Teams reads every guest tenant is asked for, because the Teams read
/// tools are always on: chats, joined teams and channels, and channel
/// messages.
const GUEST_TEAMS_READ_SCOPES: &[&str] = &[
    "Chat.Read",
    "Team.ReadBasic.All",
    "Channel.ReadBasic.All",
    "ChannelMessage.Read.All",
];

/// The Teams read tools that are always on and take `tenant`.
const GUEST_TEAMS_READS: &[&str] = &[
    "chats_unread_summary",
    "list_chats",
    "list_chat_messages",
    "list_joined_teams",
    "list_channels",
    "list_channel_messages",
    "list_channel_replies",
];

/// The Graph scopes a guest tenant is asked for: file, SharePoint and Teams
/// reads always, and the scopes of the file, SharePoint, Teams write, Planner
/// and `OneNote` families that are on. Named, not `.default`, so the admin
/// consent a guest tenant gives covers exactly this and not the home
/// registration's whole list.
pub fn guest_scopes(families: Families) -> Vec<String> {
    let mut scopes = vec!["User.Read", "Files.Read.All", "Sites.Read.All"];
    scopes.extend_from_slice(GUEST_TEAMS_READ_SCOPES);
    if families.files_write {
        scopes.push("Files.ReadWrite.All");
    }
    if families.sharepoint_write {
        scopes.push("Sites.ReadWrite.All");
    }
    if families.teams_write {
        scopes.extend_from_slice(crate::config::TEAMS_WRITE_SCOPES);
    }
    if families.planner {
        scopes.extend_from_slice(crate::config::PLANNER_SCOPES);
    }
    if families.onenote {
        // Group and site notebooks, which are the only ones a guest has.
        scopes.push("Notes.ReadWrite.All");
    }
    let mut seen = std::collections::HashSet::new();
    scopes
        .into_iter()
        .filter(|scope| seen.insert(*scope))
        .map(|scope| format!("https://graph.microsoft.com/{scope}"))
        .collect()
}

impl GuestTokens {
    /// `None` unless guest tenants are configured, a client id is set and the
    /// home tenant is a directory id: the capture binds on the home `tid`,
    /// which only a GUID can be compared with.
    pub fn new(cfg: &Config) -> Option<Self> {
        if cfg.guest_tenants.is_empty() {
            return None;
        }
        let client_id = cfg.client_id.clone()?;
        if !crate::auth::looks_like_directory_id(&cfg.tenant_id) {
            warn!(
                "guest tenants are configured but M365_MCP_TENANT_ID is not a directory id; \
                 guest access stays off"
            );
            return None;
        }
        let marker = format!("/{}/oauth2", cfg.tenant_id);
        let login_base = cfg
            .entra_token_url
            .find(&marker)
            .map(|at| cfg.entra_token_url[..at].to_owned())?;
        let http = reqwest::Client::builder()
            .timeout(Duration::from_secs(15))
            .redirect(reqwest::redirect::Policy::none())
            .user_agent(concat!("m365-mcp/", env!("CARGO_PKG_VERSION")))
            .build()
            .ok()?;
        Some(Self {
            inner: Arc::new(Inner {
                client_id,
                client_secret: cfg.client_secret().map(str::to_owned),
                login_base,
                home_tenant: cfg.tenant_id.to_ascii_lowercase(),
                callback_url: cfg.callback_url.clone(),
                resource_url: cfg.resource_url.clone(),
                allowed_subjects: cfg.allowed_subjects.clone(),
                tenants: cfg.guest_tenants.clone(),
                scopes: guest_scopes(cfg.families),
                http,
                home_refresh: Mutex::new(HashMap::new()),
                guest_refresh: Mutex::new(HashMap::new()),
                access: Mutex::new(HashMap::new()),
                tickets: Mutex::new(HashMap::new()),
                pending: Mutex::new(HashMap::new()),
                known: Mutex::new(HashMap::new()),
            }),
        })
    }

    pub fn tenants(&self) -> &[GuestTenant] {
        &self.inner.tenants
    }

    /// A configured tenant by alias or directory id.
    pub fn tenant(&self, name: &str) -> Option<&GuestTenant> {
        let name = name.trim();
        self.inner.tenants.iter().find(|tenant| {
            tenant.alias.eq_ignore_ascii_case(name) || tenant.id.eq_ignore_ascii_case(name)
        })
    }

    /// Keeps the refresh token of a **successful** token response from the
    /// **home** authority, for the subject its access token names. Nothing is
    /// kept when the response is not JSON, carries no refresh token, names
    /// another tenant, or names somebody the allowlist does not admit.
    pub fn capture(&self, body: &[u8]) {
        let Ok(parsed) = serde_json::from_slice::<Value>(body) else {
            return;
        };
        let (Some(refresh), Some(access)) = (
            parsed.get("refresh_token").and_then(Value::as_str),
            parsed.get("access_token").and_then(Value::as_str),
        ) else {
            return;
        };
        let Some(claims) = Claims::of(access) else {
            return;
        };
        if claims.sub.is_empty() || !claims.tid.eq_ignore_ascii_case(&self.inner.home_tenant) {
            return;
        }
        let allowed = &self.inner.allowed_subjects;
        if !allowed.is_empty()
            && !std::iter::once(claims.sub.trim().to_lowercase())
                .chain(claims.addresses())
                .any(|presented| allowed.contains(&presented))
        {
            return;
        }
        let key = subject_key(&claims.tid, &claims.sub);
        if let Ok(mut held) = self.inner.home_refresh.lock() {
            bounded_insert(
                &mut held,
                key,
                Held {
                    token: refresh.to_owned(),
                    at: Instant::now(),
                },
                |held| held.at,
                HOME_REFRESH_TTL,
            );
        }
    }

    fn home_refresh(&self, key: &str) -> Option<String> {
        let held = self.inner.home_refresh.lock().ok()?;
        held.get(key)
            .filter(|held| held.at.elapsed() < HOME_REFRESH_TTL)
            .map(|held| held.token.clone())
    }

    fn guest_refresh(&self, key: &str, tenant: &str) -> Option<String> {
        let held = self.inner.guest_refresh.lock().ok()?;
        held.get(&(key.to_owned(), tenant.to_owned()))
            .filter(|held| held.at.elapsed() < GUEST_REFRESH_TTL)
            .map(|held| held.token.clone())
    }

    fn cached_access(&self, key: &str, tenant: &str) -> Option<String> {
        let access = self.inner.access.lock().ok()?;
        access
            .get(&(key.to_owned(), tenant.to_owned()))
            .filter(|access| access.expires > Instant::now())
            .map(|access| access.token.clone())
    }

    fn remember(&self, key: &str, tenant: &str, redeemed: Redeemed) -> String {
        let pair = (key.to_owned(), tenant.to_owned());
        if let Some(refresh) = redeemed.refresh
            && let Ok(mut held) = self.inner.guest_refresh.lock()
        {
            bounded_insert(
                &mut held,
                pair.clone(),
                Held {
                    token: refresh,
                    at: Instant::now(),
                },
                |held| held.at,
                GUEST_REFRESH_TTL,
            );
        }
        let lifetime = Duration::from_secs(redeemed.expires_in)
            .saturating_sub(ACCESS_MARGIN)
            .max(Duration::from_secs(60));
        if let Ok(mut access) = self.inner.access.lock() {
            let now = Instant::now();
            access.retain(|_, held| held.expires > now);
            if access.len() >= CAP
                && let Some(soonest) = access
                    .iter()
                    .min_by_key(|(_, held)| held.expires)
                    .map(|(key, _)| key.clone())
            {
                access.remove(&soonest);
            }
            access.insert(
                pair,
                Access {
                    token: redeemed.access.clone(),
                    expires: now + lifetime,
                },
            );
        }
        self.note(key, tenant, Known::Connected);
        redeemed.access
    }

    fn note(&self, key: &str, tenant: &str, known: Known) {
        if let Ok(mut map) = self.inner.known.lock() {
            bounded_insert(
                &mut map,
                (key.to_owned(), tenant.to_owned()),
                (known, Instant::now()),
                |(_, at)| *at,
                GUEST_REFRESH_TTL,
            );
        }
    }

    fn known(&self, key: &str, tenant: &str) -> Option<Known> {
        let map = self.inner.known.lock().ok()?;
        map.get(&(key.to_owned(), tenant.to_owned()))
            .map(|(known, _)| *known)
    }

    /// The Graph access token `tenant` issued to the user `key` names:
    /// cached, or redeemed from the guest refresh token, or from the home one.
    pub async fn access_token(
        &self,
        key: &str,
        username: Option<&str>,
        tenant: &GuestTenant,
    ) -> Result<String, GuestError> {
        if let Some(token) = self.cached_access(key, &tenant.id) {
            return Ok(token);
        }
        let mut last = GuestError::NoHomeRefresh;
        // A refusal that tells the user what to do (sign in there, get
        // consent) is not replaced by a vaguer one from the next token.
        let actionable = |error: &GuestError| {
            matches!(
                error,
                GuestError::InteractionRequired { .. } | GuestError::ConsentRequired { .. }
            )
        };
        for (refresh, is_guest) in [
            (self.guest_refresh(key, &tenant.id), true),
            (self.home_refresh(key), false),
        ] {
            let Some(refresh) = refresh else {
                continue;
            };
            match self.redeem(&tenant.id, &refresh).await {
                Ok(redeemed) => return Ok(self.remember(key, &tenant.id, redeemed)),
                Err(refusal) => {
                    // The guest tenant ending its own session says nothing
                    // about the home refresh token, which stays.
                    if refusal.error == GuestError::RefreshExpired
                        || (is_guest && refusal.session_ended)
                    {
                        self.forget(key, &tenant.id, is_guest);
                    }
                    if actionable(&refusal.error) || !actionable(&last) {
                        last = refusal.error;
                    }
                }
            }
        }
        Err(self.with_links(key, username, tenant, last))
    }

    fn forget(&self, key: &str, tenant: &str, guest: bool) {
        if guest {
            let pair = (key.to_owned(), tenant.to_owned());
            if let Ok(mut held) = self.inner.guest_refresh.lock() {
                held.remove(&pair);
            }
            if let Ok(mut access) = self.inner.access.lock() {
                access.remove(&pair);
            }
        } else if let Ok(mut held) = self.inner.home_refresh.lock() {
            held.remove(key);
        }
    }

    /// Adds the consent URL and a connect link to the errors that need them,
    /// and records what was learned for `list_tenants`.
    fn with_links(
        &self,
        key: &str,
        username: Option<&str>,
        tenant: &GuestTenant,
        error: GuestError,
    ) -> GuestError {
        let connect = || username.map(|username| self.connect_url(key, username, tenant));
        match error {
            GuestError::ConsentRequired { .. } => {
                self.note(key, &tenant.id, Known::ConsentRequired);
                GuestError::ConsentRequired {
                    consent_url: self.consent_url(tenant),
                    connect_url: connect(),
                }
            }
            GuestError::InteractionRequired { .. } => {
                self.note(key, &tenant.id, Known::InteractionRequired);
                GuestError::InteractionRequired {
                    connect_url: connect(),
                }
            }
            GuestError::NotAGuest => {
                self.note(key, &tenant.id, Known::NotAGuest);
                GuestError::NotAGuest
            }
            other => other,
        }
    }

    /// The URL an administrator of `tenant` opens to consent for everyone
    /// there, asking for exactly [`guest_scopes`].
    pub fn consent_url(&self, tenant: &GuestTenant) -> String {
        let mut url = format!("{}/{}/v2.0/adminconsent?", self.inner.login_base, tenant.id);
        url.push_str(
            &url::form_urlencoded::Serializer::new(String::new())
                .append_pair("client_id", &self.inner.client_id)
                .append_pair("scope", &self.inner.scopes.join(" "))
                .append_pair("redirect_uri", &self.inner.callback_url)
                .append_pair("state", "adminconsent")
                .finish(),
        );
        url
    }

    /// A one-time link that starts an interactive guest sign-in for exactly
    /// this subject and tenant.
    fn connect_url(&self, key: &str, username: &str, tenant: &GuestTenant) -> String {
        let ticket = random_hex();
        if let Ok(mut tickets) = self.inner.tickets.lock() {
            bounded_insert(
                &mut tickets,
                ticket.clone(),
                Ticket {
                    key: key.to_owned(),
                    username: username.trim().to_lowercase(),
                    tenant: tenant.clone(),
                    created: Instant::now(),
                },
                |ticket| ticket.created,
                TICKET_TTL,
            );
        }
        format!("{}/oauth/guest?ticket={ticket}", self.inner.resource_url)
    }

    async fn redeem(&self, tenant_id: &str, refresh: &str) -> Result<Redeemed, Refusal> {
        let scope = format!("{} offline_access", self.inner.scopes.join(" "));
        let mut form = vec![
            ("client_id", self.inner.client_id.as_str()),
            ("grant_type", "refresh_token"),
            ("refresh_token", refresh),
            ("scope", scope.as_str()),
        ];
        if let Some(secret) = self.inner.client_secret.as_deref() {
            form.push(("client_secret", secret));
        }
        self.token_request(tenant_id, &form).await
    }

    async fn token_request(
        &self,
        tenant_id: &str,
        form: &[(&str, &str)],
    ) -> Result<Redeemed, Refusal> {
        let url = format!("{}/{tenant_id}/oauth2/v2.0/token", self.inner.login_base);
        let body = url::form_urlencoded::Serializer::new(String::new())
            .extend_pairs(form.iter().copied())
            .finish();
        let response = self
            .inner
            .http
            .post(&url)
            .header(
                reqwest::header::CONTENT_TYPE,
                "application/x-www-form-urlencoded",
            )
            .header(reqwest::header::ACCEPT, "application/json")
            .body(body)
            .send()
            .await
            .map_err(|_| GuestError::Unavailable)?;
        let status = response.status();
        let bytes = response
            .bytes()
            .await
            .map_err(|_| GuestError::Unavailable)?;
        if !status.is_success() {
            let refusal = classify(&bytes);
            if let GuestError::Upstream { code, aadsts } = &refusal.error {
                warn!(
                    upstream_error = %code,
                    upstream_description = %aadsts,
                    "guest token request refused by Entra"
                );
            }
            return Err(refusal);
        }
        let parsed: Value = serde_json::from_slice(&bytes).map_err(|_| GuestError::Unavailable)?;
        let access = parsed
            .get("access_token")
            .and_then(Value::as_str)
            .ok_or(GuestError::Unavailable)?;
        let claims = Claims::of(access).ok_or(GuestError::WrongTenant)?;
        if !claims.tid.eq_ignore_ascii_case(tenant_id) || !claims.is_graph() {
            warn!("guest token request answered for another tenant or resource; discarded");
            return Err(GuestError::WrongTenant.into());
        }
        Ok(Redeemed {
            access: access.to_owned(),
            refresh: parsed
                .get("refresh_token")
                .and_then(Value::as_str)
                .map(str::to_owned),
            expires_in: parsed
                .get("expires_in")
                .and_then(|value| {
                    value
                        .as_u64()
                        .or_else(|| value.as_str().and_then(|text| text.parse().ok()))
                })
                .unwrap_or(3600),
            claims,
        })
    }

    /// `GET /oauth/guest?ticket=…`: starts the interactive guest sign-in the
    /// ticket was issued for. The ticket is spent here.
    pub fn start(&self, ticket: &str) -> Result<String, &'static str> {
        let ticket = self
            .inner
            .tickets
            .lock()
            .ok()
            .and_then(|mut tickets| tickets.remove(ticket))
            .filter(|ticket| ticket.created.elapsed() < TICKET_TTL)
            .ok_or("unknown or expired link; ask the tool again for a new one")?;
        let state = random_hex();
        let (verifier, challenge) = pkce_pair();
        let mut url = format!(
            "{}/{}/oauth2/v2.0/authorize?",
            self.inner.login_base, ticket.tenant.id
        );
        url.push_str(
            &url::form_urlencoded::Serializer::new(String::new())
                .append_pair("client_id", &self.inner.client_id)
                .append_pair("response_type", "code")
                .append_pair("redirect_uri", &self.inner.callback_url)
                .append_pair("response_mode", "query")
                .append_pair("state", &state)
                .append_pair(
                    "scope",
                    &format!("openid offline_access {}", self.inner.scopes.join(" ")),
                )
                .append_pair("code_challenge", &challenge)
                .append_pair("code_challenge_method", "S256")
                .append_pair("login_hint", &ticket.username)
                .append_pair("prompt", "select_account")
                .finish(),
        );
        if let Ok(mut pending) = self.inner.pending.lock() {
            bounded_insert(
                &mut pending,
                state,
                Pending {
                    key: ticket.key,
                    username: ticket.username,
                    tenant: ticket.tenant,
                    verifier,
                    created: Instant::now(),
                },
                |pending| pending.created,
                TICKET_TTL,
            );
        }
        Ok(url)
    }

    /// Whether `state` is a guest sign-in this service started.
    pub fn owns_state(&self, state: &str) -> bool {
        self.inner
            .pending
            .lock()
            .is_ok_and(|pending| pending.contains_key(state))
    }

    /// The callback half of a guest sign-in. Exchanges the code at the guest
    /// authority and keeps the guest refresh token **only** if the token is
    /// that tenant's, its `idp` is the home tenant, and one of its addresses
    /// is the address of the user who asked for the link.
    pub async fn finish(&self, pairs: &HashMap<String, String>) -> (StatusCode, String) {
        let Some(pending) = pairs.get("state").and_then(|state| {
            self.inner
                .pending
                .lock()
                .ok()
                .and_then(|mut pending| pending.remove(state))
        }) else {
            return (
                StatusCode::BAD_REQUEST,
                "unknown or expired state\n".to_owned(),
            );
        };
        if pending.created.elapsed() >= TICKET_TTL {
            return (
                StatusCode::BAD_REQUEST,
                "this sign-in link expired\n".to_owned(),
            );
        }
        let alias = pending.tenant.alias.clone();
        if let Some(error) = pairs.get("error") {
            warn!(tenant = %alias, error = %error, "guest sign-in returned an error");
            return (
                StatusCode::BAD_REQUEST,
                format!(
                    "Signing in to {alias} did not complete ({error}). Ask the tool again for a \
                     new link.\n"
                ),
            );
        }
        let Some(code) = pairs.get("code") else {
            return (StatusCode::BAD_REQUEST, "missing code\n".to_owned());
        };
        let mut form = vec![
            ("client_id", self.inner.client_id.as_str()),
            ("grant_type", "authorization_code"),
            ("code", code.as_str()),
            ("redirect_uri", self.inner.callback_url.as_str()),
            ("code_verifier", pending.verifier.as_str()),
        ];
        if let Some(secret) = self.inner.client_secret.as_deref() {
            form.push(("client_secret", secret));
        }
        let redeemed = match self.token_request(&pending.tenant.id, &form).await {
            Ok(redeemed) => redeemed,
            Err(refusal) => {
                return (
                    StatusCode::BAD_GATEWAY,
                    format!(
                        "Signing in to {alias} failed: {}\n",
                        refusal.error.into_error(&alias).message
                    ),
                );
            }
        };
        if !self.same_person(&redeemed.claims, &pending.username) {
            warn!(tenant = %alias, "guest sign-in was a different person than the link was for; nothing kept");
            return (
                StatusCode::FORBIDDEN,
                format!(
                    "This link was for {}; the account that signed in to {alias} is somebody \
                     else's, so nothing was kept.\n",
                    pending.username
                ),
            );
        }
        self.remember(&pending.key, &pending.tenant.id, redeemed);
        (
            StatusCode::OK,
            format!("Connected to {alias}. You can close this tab and call the tool again.\n"),
        )
    }

    fn same_person(&self, claims: &Claims, username: &str) -> bool {
        let home = &self.inner.home_tenant;
        let idp_is_home = claims.idp.as_deref().is_some_and(|idp| {
            let idp = idp.trim_end_matches('/').to_ascii_lowercase();
            idp == format!("https://sts.windows.net/{home}")
                || idp == format!("https://login.microsoftonline.com/{home}/v2.0")
        });
        idp_is_home && claims.addresses().any(|address| address == username)
    }

    /// Per configured tenant, what this server currently knows for `key`.
    fn status(&self, key: &str) -> Vec<Value> {
        self.inner
            .tenants
            .iter()
            .map(|tenant| {
                let connected = self.cached_access(key, &tenant.id).is_some()
                    || self.guest_refresh(key, &tenant.id).is_some();
                let state = if connected {
                    "connected"
                } else {
                    match self.known(key, &tenant.id) {
                        Some(Known::ConsentRequired) => "consentRequired",
                        Some(Known::InteractionRequired) => "signInRequired",
                        Some(Known::NotAGuest) => "notAGuest",
                        Some(Known::Connected) | None => "notTriedYet",
                    }
                };
                json!({
                    "tenant": tenant.alias,
                    "tenantId": tenant.id,
                    "state": state,
                    "adminConsentUrl": self.consent_url(tenant),
                })
            })
            .collect()
    }

    fn holds_home(&self, key: &str) -> bool {
        self.home_refresh(key).is_some()
    }

    /// Holds `refresh` as `key`'s home refresh token, as `capture` would.
    #[cfg(test)]
    pub fn seed_home(&self, key: &str, refresh: &str) {
        if let Ok(mut held) = self.inner.home_refresh.lock() {
            held.insert(
                key.to_owned(),
                Held {
                    token: refresh.to_owned(),
                    at: Instant::now(),
                },
            );
        }
    }

    /// Holds `refresh` as `key`'s guest refresh token in `tenant`, as a
    /// redemption there would.
    #[cfg(test)]
    pub fn seed_guest(&self, key: &str, tenant: &str, refresh: &str) {
        if let Ok(mut held) = self.inner.guest_refresh.lock() {
            held.insert(
                (key.to_owned(), tenant.to_owned()),
                Held {
                    token: refresh.to_owned(),
                    at: Instant::now(),
                },
            );
        }
    }

    /// The home refresh token held for `key`, for assertions.
    #[cfg(test)]
    pub fn held_home(&self, key: &str) -> Option<String> {
        self.home_refresh(key)
    }

    /// The guest refresh token held for `key` in `tenant`, for assertions.
    #[cfg(test)]
    pub fn held_guest(&self, key: &str, tenant: &str) -> Option<String> {
        self.guest_refresh(key, tenant)
    }

    /// Drops every cached access token, as their expiry would.
    #[cfg(test)]
    pub fn expire_access(&self) {
        if let Ok(mut access) = self.inner.access.lock() {
            access.clear();
        }
    }
}

struct Redeemed {
    access: String,
    refresh: Option<String>,
    expires_in: u64,
    claims: Claims,
}

/// A token request that did not produce a token.
#[derive(Debug)]
struct Refusal {
    error: GuestError,
    /// Entra said the tenant's Conditional Access sign-in frequency ended the
    /// session (AADSTS70043, AADSTS70044): the refresh token that was sent is
    /// dead in that tenant and only a new sign-in there replaces it.
    session_ended: bool,
}

impl From<GuestError> for Refusal {
    fn from(error: GuestError) -> Self {
        Self {
            error,
            session_ended: false,
        }
    }
}

/// Which failure an Entra error body describes. Only `error` and the
/// `AADSTS` codes are read, and neither is a secret.
fn classify(bytes: &[u8]) -> Refusal {
    let parsed: Value = serde_json::from_slice(bytes).unwrap_or(Value::Null);
    let code = parsed
        .get("error")
        .and_then(Value::as_str)
        .unwrap_or("unparseable")
        .to_owned();
    let mut codes: Vec<u64> = parsed
        .get("error_codes")
        .and_then(Value::as_array)
        .map(|codes| codes.iter().filter_map(Value::as_u64).collect())
        .unwrap_or_default();
    let aadsts = parsed
        .get("error_description")
        .and_then(Value::as_str)
        .and_then(|text| {
            text.split_whitespace()
                .find(|word| word.starts_with("AADSTS"))
                .map(|word| word.trim_end_matches(':').to_owned())
        })
        .unwrap_or_else(|| "no AADSTS code".to_owned());
    if let Some(number) = aadsts
        .strip_prefix("AADSTS")
        .and_then(|digits| digits.parse().ok())
    {
        codes.push(number);
    }
    let any = |set: &[u64]| codes.iter().any(|code| set.contains(code));
    // Conditional Access sign-in frequency: 70043 says the refresh token
    // expired under it, 70044 the session. Both arrive as `invalid_grant`.
    let session_ended = code == "invalid_grant" && any(&[70043, 70044]);
    let error = if any(&[65001, 65004, 65005, 90094, 90095, 700_016]) {
        GuestError::ConsentRequired {
            consent_url: String::new(),
            connect_url: None,
        }
    } else if session_ended
        || code == "interaction_required"
        || any(&[
            50072, 50074, 50076, 50079, 50097, 50158, 53000, 53001, 16000,
        ])
    {
        GuestError::InteractionRequired { connect_url: None }
    } else if any(&[50020, 50034, 90072, 50177]) {
        GuestError::NotAGuest
    } else if code == "invalid_grant" && any(&[70000, 70008, 700_082, 50173, 50133, 700_084]) {
        GuestError::RefreshExpired
    } else {
        GuestError::Upstream { code, aadsts }
    };
    Refusal {
        error,
        session_ended,
    }
}

/// `GET /oauth/guest?ticket=…`.
pub async fn connect(State(guests): State<GuestTokens>, RawQuery(raw): RawQuery) -> Response {
    let ticket = url::form_urlencoded::parse(raw.unwrap_or_default().as_bytes())
        .find(|(key, _)| key == "ticket")
        .map(|(_, value)| value.into_owned())
        .unwrap_or_default();
    match guests.start(&ticket) {
        Ok(url) => Redirect::to(&url).into_response(),
        Err(why) => {
            warn!(
                endpoint = "guest",
                "rejected an unknown or expired connect ticket"
            );
            (StatusCode::BAD_REQUEST, format!("{why}\n")).into_response()
        }
    }
}

/// The page an administrator lands on after the admin-consent URL.
pub fn admin_consent_page(pairs: &HashMap<String, String>) -> Response {
    let tenant = pairs.get("tenant").map_or("their tenant", String::as_str);
    let tenant: String = tenant
        .chars()
        .filter(|c| c.is_ascii_alphanumeric() || *c == '-' || *c == '.')
        .collect();
    if pairs
        .get("admin_consent")
        .is_some_and(|value| value.eq_ignore_ascii_case("true"))
    {
        (
            StatusCode::OK,
            format!(
                "Admin consent for m365-mcp was recorded for {tenant}. Guests of that \
                 tenant can now reach it through the server. You can close this tab.\n"
            ),
        )
            .into_response()
    } else {
        let error: String = pairs
            .get("error")
            .map_or("not granted", String::as_str)
            .chars()
            .filter(|c| c.is_ascii_alphanumeric() || *c == '_')
            .collect();
        (
            StatusCode::BAD_REQUEST,
            format!("Admin consent was not recorded ({error}). You can close this tab.\n"),
        )
            .into_response()
    }
}

/// The subject key of the signed-in user in a request, and their address.
pub fn caller(ctx: &RequestContext<RoleServer>) -> Option<(String, Option<String>)> {
    ctx.extensions
        .get::<http::request::Parts>()
        .and_then(|parts| parts.extensions.get::<EntraIdentity>())
        .map(|identity| {
            (
                subject_key(&identity.tenant_id, &identity.subject),
                identity.username.clone(),
            )
        })
}

/// Tools that only ever address the signed-in user's own OneDrive, which a
/// guest does not have in another tenant.
const ME_DRIVE_ONLY: &[&str] = &[
    "sharepoint_get_my_onedrive",
    "list_followed_items",
    "unfollow_item",
];

/// Whether a tool's advertised schema takes `drive_id` without requiring it,
/// which every such tool documents as "omitted means your own OneDrive".
fn drive_is_optional(schema: &Map<String, Value>) -> bool {
    let has = schema
        .get("properties")
        .and_then(Value::as_object)
        .is_some_and(|properties| properties.contains_key("drive_id"));
    let required = schema
        .get("required")
        .and_then(Value::as_array)
        .is_some_and(|required| required.iter().any(|name| name == "drive_id"));
    has && !required
}

impl M365McpService {
    /// **A tenant on a home-only tool is refused, not ignored**, and before
    /// the general check for unknown arguments, which cannot say which tools
    /// reach a guest tenant.
    pub fn refuse_tenant_at_home(
        &self,
        name: &str,
        arguments: Option<&Map<String, Value>>,
    ) -> Result<(), ErrorData> {
        let home_only = self.guests().is_some()
            && self.advertised(name).is_some_and(|tool| {
                !tool
                    .input_schema
                    .get("properties")
                    .and_then(Value::as_object)
                    .is_some_and(|properties| properties.contains_key("tenant"))
            });
        if home_only && arguments.is_some_and(|arguments| arguments.contains_key("tenant")) {
            return Err(ErrorData::invalid_params(
                format!(
                    "{name} works in the home tenant only and takes no tenant argument; only \
                     the file, SharePoint, Teams, Planner and OneNote tools reach a guest \
                     tenant"
                ),
                None,
            ));
        }
        Ok(())
    }

    /// Takes `tenant` out of a guest-capable call's arguments and, when it
    /// names a guest tenant, returns the context with that tenant's token for
    /// the same user in place of the home one and the scope that binds every
    /// handle to it. A tool without `tenant` in its schema, or a server
    /// without guest tenants, is left exactly as it was.
    pub async fn in_tenant(
        &self,
        name: &str,
        arguments: &mut Option<Map<String, Value>>,
        mut ctx: RequestContext<RoleServer>,
    ) -> Result<(RequestContext<RoleServer>, Option<GuestScope>), ErrorData> {
        let Some(guests) = self.guests() else {
            return Ok((ctx, None));
        };
        let Some(tool) = self.advertised(name) else {
            return Ok((ctx, None));
        };
        let takes_tenant = tool
            .input_schema
            .get("properties")
            .and_then(Value::as_object)
            .is_some_and(|properties: &Map<String, Value>| properties.contains_key("tenant"));
        if !takes_tenant {
            return Ok((ctx, None));
        }
        let requested = arguments
            .as_mut()
            .and_then(|arguments| arguments.remove("tenant"));
        let requested = match requested {
            None | Some(Value::Null) => return Ok((ctx, None)),
            Some(Value::String(text)) => text,
            Some(_) => {
                return Err(ErrorData::invalid_params(
                    "tenant must be a string: home or a configured alias",
                    None,
                ));
            }
        };
        let requested = requested.trim();
        if requested.is_empty() || requested.eq_ignore_ascii_case(HOME) {
            return Ok((ctx, None));
        }
        let Some(tenant) = guests.tenant(requested).cloned() else {
            return Err(GuestError::UnknownTenant(requested.to_owned()).into_error(requested));
        };
        let drive_given = arguments
            .as_ref()
            .and_then(|arguments| arguments.get("drive_id"))
            .is_some_and(|value| value.as_str().is_some_and(|id| !id.trim().is_empty()));
        if ME_DRIVE_ONLY.contains(&name) || (drive_is_optional(&tool.input_schema) && !drive_given)
        {
            return Err(GuestError::NoOneDrive(name.to_owned()).into_error(&tenant.alias));
        }
        let (key, username) =
            caller(&ctx).ok_or_else(|| GuestError::NoIdentity.into_error(&tenant.alias))?;
        let token = guests
            .access_token(&key, username.as_deref(), &tenant)
            .await
            .map_err(|error| error.into_error(&tenant.alias))?;
        let scope = GuestScope {
            alias: tenant.alias.clone(),
            tenant_id: tenant.id.clone(),
        };
        let Some(parts) = ctx.extensions.get_mut::<http::request::Parts>() else {
            return Err(GuestError::NoIdentity.into_error(&tenant.alias));
        };
        parts.extensions.insert(AccessToken(token));
        parts.extensions.insert(scope.clone());
        Ok((ctx, Some(scope)))
    }
}

/// Names the tenant on a result produced in a guest tenant: in
/// `structuredContent` and in the text copy of it, and at the front of an
/// error.
pub fn annotate(
    result: Result<CallToolResponse, ErrorData>,
    scope: &GuestScope,
) -> Result<CallToolResponse, ErrorData> {
    match result {
        Ok(CallToolResponse::Complete(mut result)) => {
            if let Some(Value::Object(object)) = result.structured_content.as_mut() {
                let before = Value::Object(object.clone()).to_string();
                object.insert("tenant".to_owned(), json!(scope.alias));
                object.insert("tenantId".to_owned(), json!(scope.tenant_id));
                let after = Value::Object(object.clone()).to_string();
                for content in &mut result.content {
                    if let Some(text) = content.as_text()
                        && text.text == before
                    {
                        *content = rmcp::model::ContentBlock::text(after.clone());
                    }
                }
            }
            Ok(result.into())
        }
        Ok(other) => Ok(other),
        Err(mut error) => {
            error.message = format!("tenant {}: {}", scope.alias, error.message).into();
            Err(error)
        }
    }
}

/// Adds `tenant` to the schema of every file, `SharePoint`, Teams, Planner and
/// `OneNote` tool on the router, and `list_tenants`. Mail, calendar, contacts,
/// To Do, meetings, presence and the directory stay home-only: a guest has no
/// mailbox in another tenant, and the delegate routing names a home user. Called on every rebuild of the router, so a
/// switch turned on later gets it too.
pub fn extend_router(
    router: &mut ToolRouter<M365McpService>,
    guests: &GuestTokens,
    sharepoint: bool,
    families: Families,
) {
    let mut names: Vec<String> = GUEST_TEAMS_READS
        .iter()
        .map(|name| (*name).to_owned())
        .collect();
    let mut add = |source: ToolRouter<M365McpService>| {
        names.extend(source.map.keys().map(ToString::to_string));
    };
    if sharepoint {
        add(M365McpService::sharepoint_router());
        add(M365McpService::sharepoint_content_router());
    }
    if families.teams_write {
        add(M365McpService::chat_send_router());
        add(M365McpService::teams_write_family());
    }
    for (on, family) in crate::family::registered(families) {
        if on
            && matches!(
                family.name,
                "files_write" | "sharepoint_write" | "teams_write" | "planner" | "onenote"
            )
        {
            add((family.router)());
        }
    }
    if families.search {
        names.push("search_files".to_owned());
    }
    let aliases: Vec<Value> = std::iter::once(json!(HOME))
        .chain(guests.tenants().iter().map(|tenant| json!(tenant.alias)))
        .collect();
    for name in names {
        if let Some(route) = router.map.get_mut(name.as_str()) {
            let mut schema = (*route.attr.input_schema).clone();
            if let Some(Value::Object(properties)) = schema.get_mut("properties") {
                properties.insert(
                    "tenant".to_owned(),
                    json!({"type": "string", "enum": aliases, "description": TENANT_HELP}),
                );
                route.attr.input_schema = Arc::new(schema);
            }
        }
    }
    *router += M365McpService::guest_router();
}

/// The sentence both descriptions add while guest tenants are on.
pub fn sentence(guests: Option<&GuestTokens>) -> String {
    guests.map_or_else(String::new, |guests| {
        format!(
            " Guest tenants: the file, SharePoint, Teams, Planner and OneNote tools take an \
             optional tenant argument naming one of {}; a call there works with the signed-in user's own guest access in \
             that tenant, and list_tenants says which are connected.",
            guests
                .tenants()
                .iter()
                .map(|tenant| tenant.alias.as_str())
                .collect::<Vec<_>>()
                .join(", ")
        )
    })
}

#[derive(Debug, Default, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct ListTenantsParams {}

#[tool_router(router = guest_router, vis = "pub")]
impl M365McpService {
    /// The guest tenants this server is configured for and what it holds for
    /// the signed-in user in each.
    #[tool(
        description = "List the tenants the file, SharePoint, Teams, Planner and OneNote tools \
         can work in: home, and \
         each configured guest tenant with its alias, directory id, and for you whether it is \
         connected, needs its administrator's consent (adminConsentUrl is what they open), \
         needs you to sign in there, or has not been tried yet. Pass an alias as the tenant \
         argument of one of those tools.",
        annotations(
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        )
    )]
    pub async fn list_tenants(
        &self,
        _params: Parameters<ListTenantsParams>,
        ctx: RequestContext<RoleServer>,
    ) -> Result<CallToolResult, ErrorData> {
        let Some(guests) = self.guests() else {
            return Err(ErrorData::invalid_request(
                "no guest tenants are configured on this server",
                None,
            ));
        };
        let (key, _) = caller(&ctx).ok_or_else(|| GuestError::NoIdentity.into_error(HOME))?;
        structured(json!({
            "home": {"tenant": HOME},
            "homeSignInHeld": guests.holds_home(&key),
            "tenants": guests.status(&key),
        }))
    }
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]
mod tests;
