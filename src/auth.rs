//! Microsoft Entra JWT validation and bearer middleware for `/mcp`.

use std::collections::HashMap;
use std::sync::Arc;
use std::time::{Duration, Instant};

use axum::body::Body;
use axum::extract::State;
use axum::http::{HeaderValue, Request, StatusCode, header};
use axum::middleware::Next;
use axum::response::{IntoResponse, Response};
use base64::Engine;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use jsonwebtoken::{Algorithm, DecodingKey, Validation, decode, decode_header};
use serde::Deserialize;
use tokio::sync::RwLock;

use crate::config::Config;
use crate::graph::GraphClient;
use crate::oauth_metadata::www_authenticate_header;
use crate::rate_limit::TokenBucket;
use tracing::warn;

use crate::session::OwnerCheck;

#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
const JWKS_TTL: Duration = Duration::from_secs(60 * 60);
/// How long held keys stay in use while Entra does not answer.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
const JWKS_MAX_AGE: Duration = Duration::from_secs(2 * 60 * 60);

/// How long an introspection result is trusted without asking Graph again.
///
/// **This is the window in which a revoked token keeps working, and unlike a
/// token's own expiry it is ours to choose.** Sixty seconds is short enough
/// that revocation is immediate to a person and long enough that a burst of
/// tool calls costs one round trip rather than thirty.
///
/// Worth stating because it reads like the weaker option: the local signature
/// path has **no** revocation at all, so a bounded window is strictly better
/// than what verifying a signature offline gives.
const INTROSPECTION_TTL: Duration = Duration::from_secs(60);

/// A cap as well as a TTL, because a map keyed by whatever a caller presents is
/// a memory hole. Only tokens Graph accepted are ever inserted, which already
/// bounds it, and this bounds it again without depending on that.
const INTROSPECTION_CACHE_CAP: usize = 256;
/// Floor on how often an unrecognised `kid` may trigger a live refetch.
///
/// Without it, any stranger can make this process call Entra twice — discovery
/// then JWKS — simply by presenting a syntactically valid JWT with a random
/// `kid`. `/mcp` sits outside the OAuth rate limiter, so that is unbounded
/// outbound amplification: it burns sockets here and invites Entra to throttle
/// The tenant, which would break real sign-ins.
///
/// The cost is bounded and one-directional: after a genuine Entra key
/// rollover, a token signed with the new key can fail for up to this long
/// before the first refetch succeeds. Sixty seconds against an hour of
/// `JWKS_TTL` is the usual trade.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
const JWKS_MIN_REFETCH: Duration = Duration::from_secs(60);
const FETCH_TIMEOUT: Duration = Duration::from_secs(10);
const CLOCK_SKEW_SECONDS: u64 = 60;
/// Introspection calls to Graph in flight at once, for the subjects Graph
/// accepted lately and, separately, for all others.
const MAX_CONCURRENT_INTROSPECTIONS: usize = 8;
/// How long a subject keeps its own slots after Graph last accepted a token
/// of theirs, and how many subjects are remembered.
#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
const KNOWN_SUBJECT_TTL: Duration = Duration::from_secs(24 * 60 * 60);
const KNOWN_SUBJECTS_CAP: usize = 4096;
/// Bearers of subjects not accepted lately that may cost a Graph call: this
/// many at once, then one more per interval.
const UNKNOWN_BURST: u32 = 60;
const UNKNOWN_REPLENISH: Duration = Duration::from_millis(200);
/// How long a bearer waits for an introspection slot before the request is
/// answered as our dependency being unavailable.
/// Short under test, so the bound can be watched without a ten-second wait.
const INTROSPECTION_SLOT_WAIT: Duration = if cfg!(test) {
    Duration::from_millis(200)
} else {
    Duration::from_secs(10)
};
const GRAPH_APP_ID: &str = "00000003-0000-0000-c000-000000000000";
const GRAPH_AUDIENCE: &str = "https://graph.microsoft.com";
/// The scope exposed by this server's own API on the Entra registration, and
/// the only `scp` value a bearer for this resource may carry. It is what
/// separates an access token for us from an ID token, which is also audienced
/// to the client id and carries no `scp` at all.
const MCP_API_SCOPE: &str = "mcp.access";

#[derive(Clone)]
pub struct AccessToken(pub String);

impl std::fmt::Debug for AccessToken {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_tuple("AccessToken")
            .field(&"<redacted>")
            .finish()
    }
}

#[derive(Debug, Clone)]
pub struct EntraIdentity {
    pub subject: String,
    pub tenant_id: String,
    pub username: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TokenError {
    Malformed,
    UnknownKey,
    /// Signature, expiry or `nbf`. The only one of these the server cannot
    /// narrow further, because `jsonwebtoken` reports the three as one failure.
    Rejected,
    WrongIssuer,
    WrongAudience,
    WrongTenant,
    WrongClient,
    MissingScope,
    /// The token is valid and the identity in it is not on the allowlist. A
    /// distinct variant because the caller has done nothing wrong and a generic
    /// `invalid_token` would send them to re-authenticate forever.
    SubjectNotAllowed,
    /// Graph answered and said no. The token is the problem.
    ProviderRejected,
    /// Too many bearers of subjects Graph has not accepted lately, so this one
    /// was not sent to Graph.
    Throttled,
    /// Graph did not answer, or Entra's discovery did not. **Never reported as
    /// a bad token**, because a dependency outage described to somebody as
    /// "your token is invalid" costs them an afternoon at Entra.
    ProviderUnavailable,
}

#[derive(Debug, Deserialize)]
struct Claims {
    sub: String,
    iss: String,
    #[serde(default)]
    aud: Audience,
    tid: String,
    #[serde(default)]
    scp: String,
    #[serde(default)]
    preferred_username: Option<String>,
    #[serde(default)]
    upn: Option<String>,
    #[serde(default)]
    email: Option<String>,
    /// Client application the token was issued to. Entra emits `appid` on v1.0
    /// Graph tokens and `azp` on v2.0 ones.
    #[serde(default)]
    appid: Option<String>,
    #[serde(default)]
    azp: Option<String>,
    /// Read only on the introspection path, to refuse a token that is
    /// already expired before Graph is asked about it.
    #[serde(default)]
    exp: Option<u64>,
}

#[derive(Debug, Default, Deserialize)]
#[serde(untagged)]
enum Audience {
    One(String),
    Many(Vec<String>),
    #[default]
    None,
}

impl Audience {
    /// Whether this token is audienced to this server **and to nobody else**.
    ///
    /// RFC 7519 §4.1.3 requires only that one audience value identify the
    /// recipient, and `jsonwebtoken`'s `set_audience` implements exactly that,
    /// so a token reaching here has already passed the any-match rule. This is
    /// stricter on purpose: a token also audienced elsewhere is one another
    /// resource server accepts, and this tenant issues no such token, so
    /// nothing legitimate is refused by requiring the whole list to be ours.
    fn is_one_of(&self, ours: &[String]) -> bool {
        let matches = |value: &str| ours.iter().any(|own| own.eq_ignore_ascii_case(value));
        match self {
            Self::One(value) => matches(value),
            Self::Many(values) => !values.is_empty() && values.iter().all(|value| matches(value)),
            Self::None => false,
        }
    }

    fn is_graph(&self) -> bool {
        let accepted = |value: &str| {
            value.eq_ignore_ascii_case(GRAPH_APP_ID)
                || value.eq_ignore_ascii_case(GRAPH_AUDIENCE)
                || value.eq_ignore_ascii_case("https://graph.microsoft.com/")
        };
        match self {
            Self::One(value) => accepted(value),
            Self::Many(values) => values.iter().any(|value| accepted(value)),
            Self::None => false,
        }
    }
}

#[derive(Debug, Deserialize)]
struct Discovery {
    issuer: String,
    jwks_uri: String,
}

#[derive(Debug, Deserialize)]
struct Jwks {
    keys: Vec<Jwk>,
}

#[derive(Debug, Deserialize)]
struct Jwk {
    kid: String,
    #[serde(default)]
    kty: String,
    #[serde(default)]
    n: Option<String>,
    #[serde(default)]
    e: Option<String>,
}

struct KeyCache {
    issuer: String,
    keys: HashMap<String, DecodingKey>,
    fetched_at: Instant,
}

pub struct EntraValidator {
    tenant: String,
    authority: String,
    /// The audience a bearer for this server may carry, which is this
    /// registration's own client id and nothing else. **Deliberately not the
    /// DCR client id**: that is a fact about which clients may register, and
    /// `M365_MCP_DCR_CLIENT_ID` can name a different application, which would
    /// then become an accepted audience for this resource.
    resource_audiences: Vec<String>,
    /// Application ids this resource accepts tokens for. Empty until an Entra
    /// app registration exists, and then every bearer is refused.
    client_ids: Vec<String>,
    /// Used to validate a Graph token by using it. See [`Self::introspect`].
    graph: GraphClient,
    /// Digest of the bearer to the identity Graph confirmed for it, bounded by
    /// [`INTROSPECTION_TTL`] and [`INTROSPECTION_CACHE_CAP`]. Keyed by digest
    /// rather than by the token so a live credential is not sitting in a
    /// process-wide map waiting for a heap dump or a future `Debug`.
    introspected: RwLock<HashMap<String, Introspected>>,
    /// Lower-cased. Empty means unrestricted; `Config::from_env` warns at boot
    /// when it is, because a silently unrestricted server is exactly what this
    /// exists to prevent.
    allowed_subjects: Vec<String>,
    http: reqwest::Client,
    cache: RwLock<Option<KeyCache>>,
    /// Serialises refetches and carries the last attempt. Holding it across
    /// the fetch also collapses a concurrent burst of unknown-`kid` requests
    /// into a single upstream call rather than one per request.
    refresh_gate: tokio::sync::Mutex<Option<Instant>>,
    /// Bounds on the Graph calls made to introspect a bearer.
    introspections: Introspections,
}

/// **A stranger can shape a token that passes every claim check**, because the
/// tenant and client ids are public. A `sub` is not: Entra issues it per
/// application. So a subject Graph accepted lately has slots of its own, and
/// all others share theirs behind a token bucket; a flood of made-up tokens
/// then cannot hold up the people already signed in.
struct Introspections {
    known: tokio::sync::Semaphore,
    unknown: tokio::sync::Semaphore,
    unknown_rate: TokenBucket,
    /// Subject to when Graph last accepted a token of theirs.
    accepted: RwLock<HashMap<String, Instant>>,
}

impl Introspections {
    fn new() -> Self {
        Self {
            known: tokio::sync::Semaphore::new(MAX_CONCURRENT_INTROSPECTIONS),
            unknown: tokio::sync::Semaphore::new(MAX_CONCURRENT_INTROSPECTIONS),
            unknown_rate: TokenBucket::new(UNKNOWN_BURST, UNKNOWN_REPLENISH),
            accepted: RwLock::new(HashMap::new()),
        }
    }

    async fn slot(&self, subject: &str) -> Result<tokio::sync::SemaphorePermit<'_>, TokenError> {
        let known = self
            .accepted
            .read()
            .await
            .get(subject)
            .is_some_and(|at| at.elapsed() < KNOWN_SUBJECT_TTL);
        let slots = if known {
            &self.known
        } else {
            self.unknown_rate
                .take()
                .map_err(|_| TokenError::Throttled)?;
            &self.unknown
        };
        match tokio::time::timeout(INTROSPECTION_SLOT_WAIT, slots.acquire()).await {
            Ok(Ok(slot)) => Ok(slot),
            _ => Err(TokenError::ProviderUnavailable),
        }
    }

    async fn accept(&self, subject: &str) {
        let mut accepted = self.accepted.write().await;
        if accepted.len() >= KNOWN_SUBJECTS_CAP && !accepted.contains_key(subject) {
            accepted.retain(|_, at| at.elapsed() < KNOWN_SUBJECT_TTL);
            if accepted.len() >= KNOWN_SUBJECTS_CAP
                && let Some(oldest) = accepted
                    .iter()
                    .min_by_key(|(_, at)| **at)
                    .map(|(subject, _)| subject.clone())
            {
                accepted.remove(&oldest);
            }
        }
        accepted.insert(subject.to_owned(), Instant::now());
    }
}

impl EntraValidator {
    pub fn new(cfg: &Config) -> Arc<Self> {
        let http = reqwest::Client::builder()
            .timeout(FETCH_TIMEOUT)
            .user_agent(concat!("m365-mcp/", env!("CARGO_PKG_VERSION")))
            .build()
            .unwrap_or_default();
        let mut client_ids = Vec::new();
        for id in [cfg.client_id.as_ref(), cfg.dcr_client_id.as_ref()]
            .into_iter()
            .flatten()
        {
            if !client_ids.iter().any(|known: &String| known == id) {
                client_ids.push(id.clone());
            }
        }
        Arc::new(Self {
            tenant: cfg.tenant_id.clone(),
            authority: cfg.entra_authority.clone(),
            resource_audiences: cfg.client_id.clone().into_iter().collect(),
            client_ids,
            graph: GraphClient::new(),
            introspected: RwLock::new(HashMap::new()),
            allowed_subjects: cfg.allowed_subjects.clone(),
            http,
            cache: RwLock::new(None),
            refresh_gate: tokio::sync::Mutex::new(None),
            introspections: Introspections::new(),
        })
    }

    pub async fn validate(self: &Arc<Self>, token: &str) -> Result<EntraIdentity, TokenError> {
        // **The nonce chooses the path rather than refusing.** Graph stamps a
        // `nonce` in the JWT header and signs over its SHA-256, so a Graph
        // token's signature can never verify here.
        //
        // Refusing on it would refuse every sign-in: `oauth_proxy` asks Entra
        // only for Graph scopes. The two paths below are disjoint: a Graph token
        // cannot pass the local one, and Graph would refuse a token audienced to
        // us.
        if header_carries_nonce(token) {
            return self.introspect(token).await;
        }
        let header = decode_header(token).map_err(|_| TokenError::Malformed)?;
        if header.alg != Algorithm::RS256 {
            return Err(TokenError::Rejected);
        }
        let kid = header.kid.ok_or(TokenError::Malformed)?;
        let (key, issuer) = self.key_and_issuer(&kid).await?;

        let issuers = accepted_issuers(&issuer);
        let mut validation = Validation::new(Algorithm::RS256);
        // The audience is this server's own API, which is the client id rather
        // than the `api://…` URI: the URI is what a client puts in `scope`,
        // and the `aud` claim carries the bare id.
        let audiences = self.resource_audiences.clone();
        validation.set_audience(&audiences);
        validation.set_issuer(&issuers);
        validation.validate_exp = true;
        validation.validate_nbf = true;
        validation.leeway = CLOCK_SKEW_SECONDS;
        let claims = decode::<Claims>(token, &key, &validation)
            .map_err(|_| TokenError::Rejected)?
            .claims;

        self.authorize(claims, &issuers)
    }

    /// Validate a Microsoft Graph token by **using** it.
    ///
    /// A 200 from `/me` is the proof: this server cannot verify the signature,
    /// and Graph will not answer for a token it did not issue, has expired, or
    /// has had revoked. **The claims of a token Graph accepted are authentic**,
    /// which is what makes the checks below sound on an unverified decode: an
    /// attacker cannot forge a token Graph will answer for.
    ///
    /// **`client_is_bound` is the whole security of this path.** Introspection
    /// proves the token is live and whose it is; it does not prove which
    /// application it was issued to, and any app in the tenant the user has
    /// consented to could hold one.
    async fn introspect(&self, token: &str) -> Result<EntraIdentity, TokenError> {
        let key = digest(token);
        if let Some(identity) = self.cached(&key).await {
            return Ok(identity);
        }
        // **Every check that needs no network runs before Graph is asked.**
        // On an unverified decode they prove nothing about who sent the token,
        // but a token that would fail them after a 200 fails them now, so an
        // anonymous `{"nonce":…}` header with junk claims costs a parse and
        // never a Graph call. Only Graph's answer makes the claims authentic.
        let claims = unverified_claims(token).ok_or(TokenError::Malformed)?;
        if claims.exp.is_some_and(|exp| {
            exp.saturating_add(CLOCK_SKEW_SECONDS) < chrono::Utc::now().timestamp().unsigned_abs()
        }) {
            return Err(TokenError::Rejected);
        }
        let identity = self.authorize_graph(claims)?;
        let _slot = self.introspections.slot(&identity.subject).await?;
        // A concurrent request with the same bearer may have answered while
        // this one waited for a slot.
        if let Some(identity) = self.cached(&key).await {
            return Ok(identity);
        }
        match self.graph.get(token, "/me").await {
            Ok(_) => {}
            Err(error) if error.is_auth_failure() => return Err(TokenError::ProviderRejected),
            // Anything else is Graph failing rather than the token: a 5xx, a
            // timeout, a DNS failure. Reporting it as a bad token sends the
            // next person to Entra for an afternoon.
            Err(_) => return Err(TokenError::ProviderUnavailable),
        }
        self.introspections.accept(&identity.subject).await;
        self.remember(key, identity.clone()).await;
        Ok(identity)
    }

    /// Everything `authorize` does except the two checks that cannot apply: the
    /// signature, which this server cannot verify, and `mcp.access`, which a
    /// Graph token never carries.
    ///
    /// This runs before Graph is asked, on unverified claims, and its result
    /// counts only once Graph has answered 200.
    fn authorize_graph(&self, claims: Claims) -> Result<EntraIdentity, TokenError> {
        if !claims.aud.is_graph() {
            return Err(TokenError::WrongAudience);
        }
        if !issuer_matches_tenant(&claims.iss, &claims.tid) {
            return Err(TokenError::WrongTenant);
        }
        if looks_like_directory_id(&self.tenant) && !claims.tid.eq_ignore_ascii_case(&self.tenant) {
            return Err(TokenError::WrongTenant);
        }
        if !client_is_bound(&self.client_ids, &claims) {
            return Err(TokenError::WrongClient);
        }
        if !self.allowed_subjects.is_empty() && !subject_is_allowed(&self.allowed_subjects, &claims)
        {
            return Err(TokenError::SubjectNotAllowed);
        }
        Ok(EntraIdentity {
            subject: claims.sub,
            tenant_id: claims.tid,
            username: claims.upn.or(claims.preferred_username).or(claims.email),
        })
    }

    async fn cached(&self, key: &str) -> Option<EntraIdentity> {
        let cache = self.introspected.read().await;
        cache
            .get(key)
            .filter(|entry| entry.expires > Instant::now())
            .map(|entry| entry.identity.clone())
    }

    async fn remember(&self, key: String, identity: EntraIdentity) {
        let mut cache = self.introspected.write().await;
        let now = Instant::now();
        cache.retain(|_, entry| entry.expires > now);
        if cache.len() >= INTROSPECTION_CACHE_CAP {
            // Evicting the soonest-to-expire is the closest thing to oldest
            // here and needs no insertion order kept beside the map.
            if let Some(soonest) = cache
                .iter()
                .min_by_key(|(_, entry)| entry.expires)
                .map(|(key, _)| key.clone())
            {
                cache.remove(&soonest);
            }
        }
        cache.insert(
            key,
            Introspected {
                identity,
                expires: now + INTROSPECTION_TTL,
            },
        );
    }

    /// Every check that happens after the signature verifies, in one pure
    /// function so a test can drive the whole decision without a signed JWT and
    /// a JWKS stub.
    fn authorize(&self, claims: Claims, issuers: &[String]) -> Result<EntraIdentity, TokenError> {
        // One reason per check, for the log. The response stays generic,
        // because distinguishing there would tell an attacker which check to
        // work on.
        //
        // A Graph token cannot reach here: `validate` routes one to
        // `introspect` on its header nonce, and a Graph token without a nonce
        // would fail the signature check above.
        if !claims.aud.is_one_of(&self.resource_audiences) {
            return Err(TokenError::WrongAudience);
        }
        let issuer_accepted = issuers
            .iter()
            .any(|known| known.trim_end_matches('/') == claims.iss.trim_end_matches('/'));
        if !issuer_accepted {
            return Err(TokenError::WrongIssuer);
        }
        if !issuer_matches_tenant(&claims.iss, &claims.tid) {
            return Err(TokenError::WrongTenant);
        }
        if looks_like_directory_id(&self.tenant) && !claims.tid.eq_ignore_ascii_case(&self.tenant) {
            return Err(TokenError::WrongTenant);
        }
        // Fails closed when no client id is configured.
        if !client_is_bound(&self.client_ids, &claims) {
            return Err(TokenError::WrongClient);
        }
        // The consent grant is not the enforcement point. Entra hands a token to
        // anyone in the tenant who signs in, so this is the door, and a token
        // that got this far is well formed and from the right tenant and still
        // may not belong to somebody who may use this server.
        if !self.allowed_subjects.is_empty() && !subject_is_allowed(&self.allowed_subjects, &claims)
        {
            return Err(TokenError::SubjectNotAllowed);
        }
        // An ID token is also audienced to the client id and carries no `scp`,
        // so requiring the API's own scope is what stops one being accepted as
        // a bearer. That confusion is the classic one and it would pass every
        // other check here.
        if !claims
            .scp
            .split_whitespace()
            .any(|scope| scope == MCP_API_SCOPE)
        {
            return Err(TokenError::MissingScope);
        }
        Ok(EntraIdentity {
            subject: claims.sub,
            tenant_id: claims.tid,
            username: claims.preferred_username.or(claims.upn).or(claims.email),
        })
    }

    async fn key_and_issuer(
        self: &Arc<Self>,
        kid: &str,
    ) -> Result<(DecodingKey, String), TokenError> {
        if let Some(found) = self.held_key(kid, JWKS_TTL).await {
            return Ok(found);
        }
        // In its own task, because a client that disconnects must not abort
        // the fetch all others wait for.
        let this = Arc::clone(self);
        let current = tokio::spawn(async move { this.refresh_keys().await })
            .await
            .unwrap_or(false);
        match self.held_key(kid, JWKS_MAX_AGE).await {
            Some(found) => Ok(found),
            None if current => Err(TokenError::UnknownKey),
            None => Err(TokenError::ProviderUnavailable),
        }
    }

    async fn held_key(&self, kid: &str, max_age: Duration) -> Option<(DecodingKey, String)> {
        self.cache
            .read()
            .await
            .as_ref()
            .filter(|cache| cache.fetched_at.elapsed() < max_age)
            .and_then(|cache| Some((cache.keys.get(kid)?.clone(), cache.issuer.clone())))
    }

    /// Fetches the keys if a refetch is due. True when the last attempt
    /// succeeded, so the held keys are the tenant's current ones.
    ///
    /// The gate is held across the fetch: releasing it early would let a burst
    /// of unknown-`kid` requests stampede Entra in parallel.
    #[allow(unknown_lints, clippy::significant_drop_tightening)]
    async fn refresh_keys(&self) -> bool {
        let mut gate = self.refresh_gate.lock().await;
        if refetch_is_due(*gate, Instant::now()) {
            *gate = Some(Instant::now());
            if let Ok(fetched) = self.fetch_keys().await {
                *self.cache.write().await = Some(fetched);
            } else {
                warn!("JWKS refresh failed");
            }
        }
        self.cache
            .read()
            .await
            .as_ref()
            .is_some_and(|cache| Some(cache.fetched_at) >= *gate)
    }

    async fn fetch_keys(&self) -> Result<KeyCache, TokenError> {
        let discovery_url = format!(
            "{}/.well-known/openid-configuration",
            self.authority.trim_end_matches('/')
        );
        let discovery = self
            .http
            .get(discovery_url)
            .send()
            .await
            .map_err(|_| TokenError::ProviderUnavailable)?
            .error_for_status()
            .map_err(|_| TokenError::ProviderUnavailable)?
            .json::<Discovery>()
            .await
            .map_err(|_| TokenError::ProviderUnavailable)?;
        if !valid_entra_issuer(&discovery.issuer) {
            return Err(TokenError::ProviderUnavailable);
        }
        let jwks = self
            .http
            .get(&discovery.jwks_uri)
            .send()
            .await
            .map_err(|_| TokenError::ProviderUnavailable)?
            .error_for_status()
            .map_err(|_| TokenError::ProviderUnavailable)?
            .json::<Jwks>()
            .await
            .map_err(|_| TokenError::ProviderUnavailable)?;
        let keys = jwks
            .keys
            .into_iter()
            .filter(|jwk| jwk.kty == "RSA")
            .filter_map(|jwk| {
                let (modulus, exponent) = (jwk.n.as_deref()?, jwk.e.as_deref()?);
                DecodingKey::from_rsa_components(modulus, exponent)
                    .ok()
                    .map(|key| (jwk.kid, key))
            })
            .collect();
        Ok(KeyCache {
            issuer: discovery.issuer,
            keys,
            fetched_at: Instant::now(),
        })
    }
}

/// Whether an unknown-`kid` refetch may go ahead, given the last attempt.
fn refetch_is_due(last_attempt: Option<Instant>, now: Instant) -> bool {
    last_attempt.is_none_or(|last| now.duration_since(last) >= JWKS_MIN_REFETCH)
}

/// Whether the identity in a validated token may use this server.
///
/// An entry matches `sub`, `preferred_username`, `upn` or `email`, so the list
/// can be written before anybody has signed in (nobody can know their own `sub`
/// in advance) and tightened to subjects afterwards. Entries are already
/// lower-cased by `parse_allowed_subjects`; the claims are folded here.
///
/// `to_lowercase` is Unicode lowercasing rather than full case folding, so a
/// pathological Unicode-equivalent spelling would be refused rather than
/// admitted. Left as is: these are ASCII UPNs and a folding crate is not worth
/// the dependency, and the error is in the safe direction.
fn subject_is_allowed(allowed: &[String], claims: &Claims) -> bool {
    [
        Some(claims.sub.as_str()),
        claims.preferred_username.as_deref(),
        claims.upn.as_deref(),
        claims.email.as_deref(),
    ]
    .into_iter()
    .flatten()
    .any(|presented| {
        // Trim before folding. Entra is not obliged to hand back an unpadded
        // claim, and the failure would be a refusal rather than an admission:
        // safe, and impossible for the person locked out to diagnose.
        let presented = presented.trim().to_lowercase();
        allowed.contains(&presented)
    })
}

/// One cache entry: the identity Graph confirmed, and when to stop believing it.
struct Introspected {
    identity: EntraIdentity,
    expires: Instant,
}

/// SHA-256, hex. Used only as a cache key, never as a credential.
pub fn digest(token: &str) -> String {
    use sha2::{Digest, Sha256};
    hex::encode(Sha256::digest(token.as_bytes()))
}

/// The claims of a token whose signature this server cannot check.
///
/// **Read before Graph is asked, so on their own they prove nothing.** They
/// serve as a cheap filter, and count only once Graph has answered 200 for the
/// same token: nobody can forge a token Graph answers for.
fn unverified_claims(token: &str) -> Option<Claims> {
    let mut parts = token.split('.');
    let payload = parts.nth(1)?;
    serde_json::from_slice(&URL_SAFE_NO_PAD.decode(payload).ok()?).ok()
}

/// Whether the token was issued to **this** application.
///
/// **Fails closed on an empty `client_ids`**, because `.any` over an empty
/// slice is false and that is deliberate: an
/// unconfigured server refusing every bearer is loud and recoverable, and one
/// accepting any tenant member's token from any application is neither.
fn client_is_bound(client_ids: &[String], claims: &Claims) -> bool {
    [claims.appid.as_deref(), claims.azp.as_deref()]
        .into_iter()
        .flatten()
        .any(|presented| {
            client_ids
                .iter()
                .any(|known| known.eq_ignore_ascii_case(presented))
        })
}

/// The one issuer this server accepts: the one its tenant's discovery document
/// advertises.
///
/// Never the v1.0 form `https://sts.windows.net/{tid}/`, which Graph tokens
/// carry: `header_carries_nonce` sends those to introspection.
fn accepted_issuers(discovery_issuer: &str) -> Vec<String> {
    vec![discovery_issuer.to_owned()]
}

/// Whether the JWT header carries a `nonce`, which marks a Microsoft Graph
/// token whose signature is over the transformed value.
///
/// `jsonwebtoken::Header` has a fixed set of fields and `nonce` is not among
/// them, so the first segment is read directly. A token that cannot be parsed
/// this far is left to `decode_header`, which reports it as malformed.
fn header_carries_nonce(token: &str) -> bool {
    let Some(segment) = token.split('.').next() else {
        return false;
    };
    let Ok(bytes) = URL_SAFE_NO_PAD.decode(segment) else {
        return false;
    };
    serde_json::from_slice::<serde_json::Value>(&bytes)
        .is_ok_and(|header| header.get("nonce").is_some_and(|value| !value.is_null()))
}

fn valid_entra_issuer(issuer: &str) -> bool {
    let Ok(url) = url::Url::parse(issuer) else {
        return false;
    };
    url.scheme() == "https"
        && url.host_str() == Some("login.microsoftonline.com")
        && url.path().ends_with("/v2.0")
}

fn issuer_matches_tenant(issuer: &str, tenant_id: &str) -> bool {
    let Ok(url) = url::Url::parse(issuer) else {
        return false;
    };
    url.path_segments()
        .and_then(|mut segments| segments.next())
        .is_some_and(|segment| segment.eq_ignore_ascii_case(tenant_id))
}

pub fn looks_like_directory_id(value: &str) -> bool {
    value.len() == 36
        && value
            .chars()
            .enumerate()
            .all(|(index, character)| match index {
                8 | 13 | 18 | 23 => character == '-',
                _ => character.is_ascii_hexdigit(),
            })
}

#[derive(Clone)]
pub struct AuthState {
    pub resource_url: String,
    /// Named in the 401 challenge: `Config::graph_scopes`, so a delegate
    /// mount asks for the delegate's scopes and not the owner's.
    pub graph_scopes: &'static [&'static str],
    pub validator: Arc<EntraValidator>,
    /// The same manager the transport uses, so an ownership check and the
    /// transport's answer are about one set of sessions.
    pub sessions: Arc<crate::session::CappedSessionManager>,
}

const SESSION_HEADER: &str = "mcp-session-id";

pub async fn bearer_auth(
    State(state): State<AuthState>,
    mut request: Request<Body>,
    next: Next,
) -> Response {
    let method = method_class(request.method());
    let Some(token) = extract_bearer(request.headers().get(header::AUTHORIZATION)) else {
        // Fixed fields only, like every rejection line here: never a header
        // value, the token, a query string or a session id.
        tracing::warn!(
            endpoint = "mcp",
            status = 401,
            method,
            reason = "no bearer",
            "bearer rejected"
        );
        return unauthorized(&state.resource_url, state.graph_scopes, None);
    };
    match state.validator.validate(&token).await {
        Ok(identity) => {
            let subject = identity.subject.clone();
            let presented = request
                .headers()
                .get(SESSION_HEADER)
                .and_then(|value| value.to_str().ok())
                .map(str::to_owned);

            // A session id is accepted on any request bearing a valid token,
            // so it must be checked against its creator. `Unknown` means the id
            // is not a live session, and the transport answers that with the
            // 404 that sends a client back to `initialize`; a live session
            // without a recorded owner is `Foreign` and refused here.
            if let Some(session_id) = presented.as_deref()
                && state.sessions.check_owner(session_id, &subject) == OwnerCheck::Foreign
            {
                warn!(
                    endpoint = "mcp",
                    "rejected a session id belonging to a different subject"
                );
                return (StatusCode::FORBIDDEN, "session belongs to another user\n")
                    .into_response();
            }

            request.extensions_mut().insert(identity);
            request.extensions_mut().insert(AccessToken(token));
            let response = next.run(request).await;

            // No session id on the way in, one on the way out: the transport
            // just created it, and this caller owns it. The binding is removed
            // with the session itself, whether by DELETE or by idle timeout.
            if presented.is_none()
                && let Some(issued) = response
                    .headers()
                    .get(SESSION_HEADER)
                    .and_then(|value| value.to_str().ok())
            {
                state.sessions.bind_owner(issued, &subject);
            }
            response
        }
        // The reason goes in the log, never in the response: a caller learns
        // only that the token was refused.
        Err(error) => {
            let status = match error {
                TokenError::ProviderUnavailable | TokenError::Throttled => {
                    StatusCode::SERVICE_UNAVAILABLE
                }
                TokenError::SubjectNotAllowed => StatusCode::FORBIDDEN,
                _ => StatusCode::UNAUTHORIZED,
            };
            tracing::warn!(
                endpoint = "mcp",
                status = status.as_u16(),
                method,
                reason = rejection_reason(error),
                "bearer rejected"
            );
            match error {
                TokenError::ProviderUnavailable | TokenError::Throttled => {
                    (status, "token validation is temporarily unavailable\n").into_response()
                }
                // 403 rather than 401, and a body that names the cause. The
                // token is valid: `invalid_token` would put a client into a
                // re-authenticate loop that can never succeed.
                TokenError::SubjectNotAllowed => (
                    status,
                    "this account is not on the allowlist for this server\n",
                )
                    .into_response(),
                _ => unauthorized(
                    &state.resource_url,
                    state.graph_scopes,
                    Some("invalid_token"),
                ),
            }
        }
    }
}

/// The request method for a log line, or `OTHER` for an extension method a
/// client made up.
pub const fn method_class(method: &axum::http::Method) -> &'static str {
    use axum::http::Method;
    match *method {
        Method::GET => "GET",
        Method::POST => "POST",
        Method::PUT => "PUT",
        Method::DELETE => "DELETE",
        Method::PATCH => "PATCH",
        Method::HEAD => "HEAD",
        Method::OPTIONS => "OPTIONS",
        _ => "OTHER",
    }
}

/// One short reason per rejection, for the log line. Exhaustive on purpose: a
/// new `TokenError` variant will not compile until it has a reason here.
const fn rejection_reason(error: TokenError) -> &'static str {
    match error {
        TokenError::Malformed => "not a well-formed JWT",
        TokenError::UnknownKey => "signing key not in the tenant JWKS",
        TokenError::Rejected => "signature, expiry or nbf",
        TokenError::WrongIssuer => "issuer is not one this tenant's discovery names",
        TokenError::WrongAudience => "audience is not this server's API",
        TokenError::WrongTenant => "tid does not match the configured tenant",
        TokenError::WrongClient => "appid/azp is not this application",
        TokenError::MissingScope => "scp lacks mcp.access",
        TokenError::SubjectNotAllowed => "subject is not on the allowlist",
        // Written for somebody holding the log and not the source: one of
        // these two sends the reader to the token, the other to this server.
        TokenError::ProviderRejected => {
            "Microsoft Graph refused this token: expired, revoked, or not for this tenant"
        }
        TokenError::Throttled => {
            "too many bearers of subjects not seen lately; this one was not sent to Graph"
        }
        TokenError::ProviderUnavailable => {
            "Microsoft Graph did not answer; this is our dependency failing, not the token"
        }
    }
}

fn extract_bearer(value: Option<&HeaderValue>) -> Option<String> {
    let raw = value?.to_str().ok()?.trim();
    let (scheme, token) = raw.split_once(' ')?;
    if !scheme.eq_ignore_ascii_case("Bearer") {
        return None;
    }
    let token = token.trim();
    (!token.is_empty()).then(|| token.to_owned())
}

fn unauthorized(resource_url: &str, scopes: &[&str], error: Option<&str>) -> Response {
    let challenge = www_authenticate_header(resource_url, scopes, error);
    let header_value =
        HeaderValue::from_str(&challenge).unwrap_or_else(|_| HeaderValue::from_static("Bearer"));
    let mut response = (StatusCode::UNAUTHORIZED, "unauthorized\n").into_response();
    response
        .headers_mut()
        .insert(header::WWW_AUTHENTICATE, header_value);
    response
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used)]
mod tests {
    use super::*;
    use aws_lc_rs::{
        rand::SystemRandom,
        rsa::{KeyPair, KeySize},
        signature::{KeyPair as _, RSA_PKCS1_SHA256},
    };
    use base64::engine::general_purpose::URL_SAFE_NO_PAD;

    /// Without a floor, any stranger can make this process call Entra twice
    /// per request — discovery then JWKS — by presenting a syntactically valid
    /// JWT with a random `kid`, on an endpoint that sits outside the OAuth
    /// rate limiter.
    #[test]
    fn an_unknown_kid_cannot_refetch_the_jwks_on_every_request() {
        let now = Instant::now();
        assert!(
            refetch_is_due(None, now),
            "the very first refetch must be allowed"
        );
        assert!(
            !refetch_is_due(Some(now), now),
            "a second refetch in the same instant must be refused"
        );
        assert!(
            !refetch_is_due(Some(now), now + JWKS_MIN_REFETCH / 2),
            "a refetch inside the cooldown must be refused"
        );
    }

    /// Key rollover must still converge: the cooldown delays the first
    /// successful refetch, it does not prevent one.
    #[test]
    fn a_refetch_becomes_due_again_once_the_cooldown_passes() {
        let now = Instant::now();
        assert!(refetch_is_due(Some(now), now + JWKS_MIN_REFETCH));
        assert!(refetch_is_due(
            Some(now),
            now + JWKS_MIN_REFETCH + Duration::from_secs(1)
        ));
        assert!(
            JWKS_MIN_REFETCH < JWKS_TTL,
            "the cooldown must be shorter than the cache lifetime, or a \
             rollover could never be picked up"
        );
    }

    #[test]
    fn bearer_extraction_never_accepts_an_empty_credential() {
        for raw in ["Bearer", "Bearer ", "Basic abc"] {
            let value = HeaderValue::from_str(raw).ok();
            assert!(extract_bearer(value.as_ref()).is_none(), "{raw:?}");
        }
        let value = HeaderValue::from_static("Bearer abc.def.ghi");
        assert_eq!(extract_bearer(Some(&value)).as_deref(), Some("abc.def.ghi"));
    }

    #[test]
    fn tokens_must_name_our_application() {
        let claims = |appid: Option<&str>, azp: Option<&str>| Claims {
            sub: "subject".to_owned(),
            iss: "https://login.microsoftonline.com/example.net/v2.0".to_owned(),
            aud: Audience::One(GRAPH_AUDIENCE.to_owned()),
            tid: "example.net".to_owned(),
            scp: "User.Read".to_owned(),
            preferred_username: None,
            upn: None,
            email: None,
            appid: appid.map(str::to_owned),
            azp: azp.map(str::to_owned),
            exp: None,
        };
        let ours = vec!["11111111-2222-3333-4444-555555555555".to_owned()];
        assert!(client_is_bound(&ours, &claims(Some(&ours[0]), None)));
        assert!(client_is_bound(&ours, &claims(None, Some(&ours[0]))));
        // Another app in the same tenant holds a perfectly valid Graph token.
        assert!(!client_is_bound(
            &ours,
            &claims(Some("99999999-9999-9999-9999-999999999999"), None)
        ));
        assert!(!client_is_bound(&ours, &claims(None, None)));
    }

    const ISSUER: &str = "https://login.microsoftonline.com/dir-id/v2.0";
    /// What Entra stamps on a v1.0 Graph token for the same tenant. Kept because
    /// a Graph token reaching this server is a real case that must be refused,
    /// not because it is accepted.
    const V1_ISSUER: &str = "https://sts.windows.net/dir-id/";
    const OUR_APP: &str = "11111111-2222-3333-4444-555555555555";
    /// A second registration in the same tenant, for the cases that must not
    /// confuse it with ours.
    const OTHER_APP: &str = "99999999-9999-9999-9999-999999999999";

    fn issuers() -> Vec<String> {
        accepted_issuers(ISSUER)
    }

    /// A bearer audienced to this server, in the shape of a real token.
    ///
    /// `aud` is the **client id** and not the `api://…` URI: the URI is what a
    /// client puts in `scope`. `azp` is set and `appid` is absent, which is the
    /// v2.0 pairing. `preferred_username` is populated and `upn` is not, which
    /// is the exact mirror of the v1.0 Graph token, where only `upn` was.
    fn tenant_claims(sub: &str, upn: Option<&str>) -> Claims {
        Claims {
            sub: sub.to_owned(),
            iss: ISSUER.to_owned(),
            aud: Audience::One(OUR_APP.to_owned()),
            tid: "dir-id".to_owned(),
            scp: MCP_API_SCOPE.to_owned(),
            preferred_username: upn.map(str::to_owned),
            upn: None,
            email: None,
            appid: None,
            azp: Some(OUR_APP.to_owned()),
            exp: None,
        }
    }

    /// A Microsoft Graph token, for the cases that must refuse one.
    fn graph_claims() -> Claims {
        Claims {
            sub: "his-sub".to_owned(),
            iss: V1_ISSUER.to_owned(),
            aud: Audience::One(GRAPH_AUDIENCE.to_owned()),
            tid: "dir-id".to_owned(),
            scp: "User.Read Mail.Read".to_owned(),
            preferred_username: None,
            upn: Some("jordan.example@example.net".to_owned()),
            email: None,
            appid: Some(OUR_APP.to_owned()),
            azp: None,
            exp: None,
        }
    }

    fn validator(allowed: &[&str]) -> Arc<EntraValidator> {
        // Port 1 is unreachable, so any test that reaches Graph without
        // meaning to fails loudly rather than talking to the real one.
        validator_at(allowed, "http://127.0.0.1:1/v1.0")
    }

    fn validator_at(allowed: &[&str], graph_base: &str) -> Arc<EntraValidator> {
        Arc::new(EntraValidator {
            graph: GraphClient::with_base_url(graph_base),
            introspected: RwLock::new(HashMap::new()),
            tenant: "dir-id".to_owned(),
            authority: "https://login.microsoftonline.com/dir-id".to_owned(),
            resource_audiences: vec![OUR_APP.to_owned()],
            client_ids: vec![OUR_APP.to_owned()],
            allowed_subjects: allowed.iter().map(|s| s.to_lowercase()).collect(),
            http: reqwest::Client::new(),
            cache: RwLock::new(None),
            refresh_gate: tokio::sync::Mutex::new(None),
            introspections: Introspections::new(),
        })
    }

    /// Goes through `validate` rather than `authorize`, because a token can
    /// fail inside `jsonwebtoken::decode` before `authorize` runs. The signing
    /// key is stubbed into the cache because `key_and_issuer` reads it before
    /// the network, so no JWKS server is needed.
    #[tokio::test]
    async fn validate_accepts_the_audienced_token_end_to_end() {
        let validator = validator(&[]);
        let token = signed_token(&validator).await;
        let identity = validator.validate(&token).await;
        assert!(
            identity.is_ok(),
            "a token audienced to this server must survive decode and authorize: {identity:?}"
        );
        let identity = identity.expect("checked above");
        assert_eq!(identity.subject, "fixture-subject");
        assert_eq!(identity.tenant_id, "dir-id");
    }

    /// A Graph token is routed to introspection before any signature work,
    /// because its signature cannot verify here. With Graph unreachable the
    /// answer is `ProviderUnavailable`; the local path would have said
    /// `Rejected` and never made a call.
    #[tokio::test]
    async fn validate_routes_a_graph_token_to_introspection_not_to_the_signature() {
        let validator = validator(&[]);
        let token = graph_token(OUR_APP, "jordan.example@example.net");
        assert!(matches!(
            validator.validate(&token).await,
            Err(TokenError::ProviderUnavailable)
        ));
    }

    /// A Graph-shaped token built here rather than signed.
    ///
    /// **`introspect` never checks the signature**, by design and of necessity,
    /// so these need no key: the header carries a `nonce` to route them and the
    /// claims are whatever the case needs. That is also the sharpest statement
    /// of what this path relies on, which is Graph answering.
    fn graph_token(appid: &str, upn: &str) -> String {
        graph_token_for("his-oid", appid, upn)
    }

    fn graph_token_for(subject: &str, appid: &str, upn: &str) -> String {
        let header = serde_json::json!({"alg":"RS256","kid":"k","typ":"JWT","nonce":"n","x5t":"x"});
        let claims = serde_json::json!({
            "sub": subject,
            "iss": V1_ISSUER,
            "aud": GRAPH_AUDIENCE,
            "tid": "dir-id",
            "scp": "User.Read Mail.Read Calendars.Read Chat.Read",
            "upn": upn,
            "appid": appid,
        });
        format!("{}.{}.sig", b64url(&header), b64url(&claims))
    }

    fn b64url(value: &serde_json::Value) -> String {
        URL_SAFE_NO_PAD.encode(value.to_string())
    }

    /// A Graph that answers however the case needs, and counts.
    async fn stub_graph(status: StatusCode) -> (String, Arc<std::sync::atomic::AtomicUsize>) {
        use axum::Router;
        let hits = Arc::new(std::sync::atomic::AtomicUsize::new(0));
        let counter = Arc::clone(&hits);
        let app = Router::new().fallback(move || {
            let counter = Arc::clone(&counter);
            async move {
                counter.fetch_add(1, std::sync::atomic::Ordering::SeqCst);
                (
                    status,
                    axum::Json(serde_json::json!({
                        "userPrincipalName": "jordan.example@example.net",
                        "id": "his-oid"
                    })),
                )
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });
        (format!("http://{addr}/v1.0"), hits)
    }

    /// Session ownership and admission through the route `main` mounts:
    /// `bearer_auth`, then admission, then the transport, over one manager.
    /// A test on `check_owner` alone would stay green if the middleware
    /// stopped calling it, or were handed a different manager than the
    /// transport's.
    #[tokio::test]
    #[allow(clippy::too_many_lines)]
    async fn a_session_is_usable_only_by_its_creator_and_a_full_server_is_503() {
        use tower::ServiceExt;
        let (base, _) = stub_graph(StatusCode::OK).await;
        let sessions = Arc::new(crate::session::CappedSessionManager::with_limits(
            1,
            Duration::from_secs(3600),
        ));
        let app = crate::mcp_routes::<()>(
            GraphClient::with_base_url(&base),
            crate::draft_ledger::DraftLedger::in_memory(),
            None,
            None,
            false,
            false,
            crate::config::Families::default(),
            &crate::tool_access::ToolAccess::default(),
            AuthState {
                resource_url: "https://m365-mcp.example.net".to_owned(),
                graph_scopes: crate::config::GRAPH_SCOPES,
                validator: validator_at(&[], &base),
                sessions: Arc::clone(&sessions),
            },
            rmcp::transport::streamable_http_server::StreamableHttpServerConfig::default(),
        )
        .unwrap();
        let alice = graph_token_for("alice-sub", OUR_APP, "alice@example.net");
        let bob = graph_token_for("bob-sub", OUR_APP, "bob@example.net");
        let request = |token: &str, session: Option<&str>, body: serde_json::Value| {
            let mut builder = Request::builder()
                .method(axum::http::Method::POST)
                .uri("/mcp")
                .header(header::HOST, "localhost")
                .header(header::AUTHORIZATION, format!("Bearer {token}"))
                .header(header::CONTENT_TYPE, "application/json")
                .header(header::ACCEPT, "application/json, text/event-stream");
            if let Some(session) = session {
                builder = builder
                    .header(SESSION_HEADER, session)
                    .header("mcp-protocol-version", "2025-06-18");
            }
            builder.body(Body::from(body.to_string())).unwrap()
        };
        let initialize = serde_json::json!({
            "jsonrpc": "2.0", "id": 1, "method": "initialize",
            "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "test-client", "version": "1.0.0"}
            }
        });
        let tools_list = serde_json::json!({"jsonrpc":"2.0","id":2,"method":"tools/list"});

        let created = app
            .clone()
            .oneshot(request(&alice, None, initialize.clone()))
            .await
            .unwrap();
        assert_eq!(created.status(), StatusCode::OK);
        let session = created
            .headers()
            .get(SESSION_HEADER)
            .unwrap()
            .to_str()
            .unwrap()
            .to_owned();

        let foreign = app
            .clone()
            .oneshot(request(&bob, Some(&session), tools_list.clone()))
            .await
            .unwrap();
        assert_eq!(foreign.status(), StatusCode::FORBIDDEN);

        // Over rmcp's own body limit, as a 4 MiB file in base64 is.
        let mut large = tools_list.clone();
        large["params"] = serde_json::json!({"_meta": {"pad": "x".repeat(6 * 1024 * 1024)}});
        for body in [tools_list, large] {
            let owned = app.clone().oneshot(request(&alice, Some(&session), body));
            assert_eq!(owned.await.unwrap().status(), StatusCode::OK);
        }

        let full = app
            .clone()
            .oneshot(request(&bob, None, initialize))
            .await
            .unwrap();
        assert_eq!(full.status(), StatusCode::SERVICE_UNAVAILABLE);
        assert!(full.headers().contains_key(header::RETRY_AFTER));

        let closed = app
            .oneshot(
                Request::builder()
                    .method(axum::http::Method::DELETE)
                    .uri("/mcp")
                    .header(header::HOST, "localhost")
                    .header(header::AUTHORIZATION, format!("Bearer {alice}"))
                    .header(SESSION_HEADER, &session)
                    .header("mcp-protocol-version", "2025-06-18")
                    .body(Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert!(closed.status().is_success(), "DELETE: {}", closed.status());
        assert_eq!(
            sessions.check_owner(&session, "alice-sub"),
            crate::session::OwnerCheck::Unknown,
            "closing a session must drop its owner with it"
        );
    }

    #[tokio::test]
    async fn a_graph_token_graph_answers_for_is_accepted() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let identity = validator
            .validate(&graph_token(OUR_APP, "jordan.example@example.net"))
            .await
            .expect("Graph answered 200, so the token is live");
        assert_eq!(identity.tenant_id, "dir-id");
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 1);
    }

    /// **The test that matters. If this ever passes, nothing else in this path
    /// is worth anything.**
    ///
    /// Introspection proves a token is live and whose it is. It does **not**
    /// prove which application it was issued to, and any app in the tenant the
    /// user has consented to could hold one. `client_is_bound` is the only
    /// thing standing between this server and all of them, so the case is a
    /// token Graph answers `200` for, from a different application.
    #[tokio::test]
    async fn a_live_token_from_another_application_is_refused_despite_a_200() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let result = validator
            .validate(&graph_token(OTHER_APP, "jordan.example@example.net"))
            .await;
        assert!(
            matches!(result, Err(TokenError::WrongClient)),
            "a live token from another application was accepted"
        );
        // Refused on its claims before Graph is asked: a 200 for it would
        // change nothing, and an anonymous caller cannot make us ask.
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 0);
    }

    /// A token from **another tenant** that Graph answers `200` for.
    ///
    /// The tenant is a directory id here, unlike in the other tests, because
    /// `looks_like_directory_id` decides whether the check runs.
    #[tokio::test]
    async fn a_live_token_from_another_tenant_is_refused_despite_a_200() {
        const OUR_TENANT: &str = "00000001-0000-4000-8000-000000000001";
        const THEIR_TENANT: &str = "11111111-2222-3333-4444-555555555555";

        let (base, hits) = stub_graph(StatusCode::OK).await;
        let mut validator = validator_at(&[], &base);
        Arc::get_mut(&mut validator).unwrap().tenant = OUR_TENANT.to_owned();

        let header = serde_json::json!({"alg":"RS256","kid":"k","typ":"JWT","nonce":"n"});
        let claims = serde_json::json!({
            "sub": "their-oid",
            // Self-consistent on purpose: the issuer names the same tenant the
            // token claims, so `issuer_matches_tenant` passes and only the
            // check against **our** configured tenant can refuse it.
            "iss": format!("https://sts.windows.net/{THEIR_TENANT}/"),
            "aud": GRAPH_AUDIENCE,
            "tid": THEIR_TENANT,
            "scp": "User.Read",
            "upn": "someone@elsewhere.example",
            "appid": OUR_APP,
        });
        let token = format!("{}.{}.sig", b64url(&header), b64url(&claims));

        assert!(
            matches!(
                validator.validate(&token).await,
                Err(TokenError::WrongTenant)
            ),
            "a live token from another tenant was accepted"
        );
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 0);
    }

    /// The audience check on the introspection path, which nothing reached.
    ///
    /// A token with a nonce header and an audience that is not Graph should not
    /// be accepted even if something answers `200` for it. Only a stub can
    /// produce that pair, which is exactly why it is worth a test: real Graph
    /// would never answer for such a token, so the check is defence against
    /// this server being pointed at something that is not Graph.
    #[tokio::test]
    async fn a_nonce_token_not_audienced_to_graph_is_refused_even_on_a_200() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let header = serde_json::json!({"alg":"RS256","kid":"k","typ":"JWT","nonce":"n"});
        let claims = serde_json::json!({
            "sub": "his-oid",
            "iss": V1_ISSUER,
            "aud": "some-other-resource",
            "tid": "dir-id",
            "scp": "User.Read",
            "upn": "jordan.example@example.net",
            "appid": OUR_APP,
        });
        let token = format!("{}.{}.sig", b64url(&header), b64url(&claims));
        assert!(matches!(
            validator.validate(&token).await,
            Err(TokenError::WrongAudience)
        ));
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 0);
    }

    /// An anonymous loop of `{"nonce":"x"}.{}.x` must not cost one outbound
    /// request each. Junk, expired, foreign-app, foreign-tenant and
    /// non-allowlisted claims are all refused before Graph is asked; a token
    /// that passes them is introspected once and then cached.
    #[tokio::test]
    async fn a_bearer_that_fails_its_claims_never_reaches_graph() {
        const OUR_TENANT: &str = "00000001-0000-4000-8000-000000000001";
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let mut validator = validator_at(&["jordan.example@example.net"], &base);
        Arc::get_mut(&mut validator).unwrap().tenant = OUR_TENANT.to_owned();
        let header = serde_json::json!({"alg":"RS256","kid":"k","typ":"JWT","nonce":"n"});
        let token = |changes: serde_json::Value| {
            let mut claims = serde_json::json!({
                "sub": "his-oid",
                "iss": format!("https://sts.windows.net/{OUR_TENANT}/"),
                "aud": "00000003-0000-0000-c000-000000000000",
                "tid": OUR_TENANT,
                "scp": "User.Read",
                "upn": "jordan.example@example.net",
                "appid": OUR_APP,
                "exp": chrono::Utc::now().timestamp() + 3600,
            });
            for (key, value) in changes.as_object().unwrap() {
                claims[key] = value.clone();
            }
            format!("{}.{}.sig", b64url(&header), b64url(&claims))
        };
        let junk = format!("{}.e30.x", b64url(&serde_json::json!({"nonce": "x"})));
        let refused = [
            junk,
            token(serde_json::json!({"exp": chrono::Utc::now().timestamp() - 3600})),
            token(serde_json::json!({"appid": OTHER_APP})),
            token(serde_json::json!({
                "tid": "11111111-2222-3333-4444-555555555555",
                "iss": "https://sts.windows.net/11111111-2222-3333-4444-555555555555/",
            })),
            token(serde_json::json!({"upn": "someone.else@example.net"})),
        ];
        for bearer in &refused {
            assert!(validator.validate(bearer).await.is_err(), "{bearer}");
        }
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 0);

        let good = token(serde_json::json!({}));
        for _ in 0..3 {
            validator
                .validate(&good)
                .await
                .expect("a live, allowlisted token");
        }
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 1);
    }

    /// Introspections in flight are bounded: with every slot taken, a bearer
    /// waits and is then answered as our dependency being unavailable, never
    /// sent to Graph as an extra concurrent call.
    #[tokio::test]
    async fn introspection_calls_in_flight_are_bounded() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let held = validator
            .introspections
            .unknown
            .acquire_many(u32::try_from(MAX_CONCURRENT_INTROSPECTIONS).unwrap())
            .await
            .unwrap();
        let result = validator
            .validate(&graph_token(OUR_APP, "jordan.example@example.net"))
            .await;
        assert!(
            matches!(result, Err(TokenError::ProviderUnavailable)),
            "{result:?}"
        );
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 0);
        drop(held);
    }

    /// Made-up tokens cannot hold up a person Graph accepted before: that
    /// subject has slots of its own, also with a new token and with the rate
    /// for unknown subjects spent.
    #[tokio::test]
    async fn a_flood_of_unknown_subjects_does_not_block_a_known_one() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let token = |subject: &str, upn: &str| graph_token_for(subject, OUR_APP, upn);
        validator
            .validate(&token("known", "a@example.net"))
            .await
            .expect("the first token");

        let held = validator
            .introspections
            .unknown
            .acquire_many(u32::try_from(MAX_CONCURRENT_INTROSPECTIONS).unwrap())
            .await
            .unwrap();
        validator.introspected.write().await.clear();
        for upn in ["a@example.net", "renewed@example.net"] {
            assert!(
                validator.validate(&token("known", upn)).await.is_ok(),
                "{upn}"
            );
        }
        drop(held);

        while validator.introspections.unknown_rate.take().is_ok() {}
        assert!(matches!(
            validator
                .validate(&token("stranger", "s@example.net"))
                .await,
            Err(TokenError::Throttled)
        ));
        validator.introspected.write().await.clear();
        assert!(
            validator
                .validate(&token("known", "a@example.net"))
                .await
                .is_ok()
        );
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 4);
    }

    #[tokio::test]
    async fn graph_saying_no_is_the_tokens_fault_and_says_so() {
        let (base, _) = stub_graph(StatusCode::UNAUTHORIZED).await;
        let validator = validator_at(&[], &base);
        assert!(matches!(
            validator.validate(&graph_token(OUR_APP, "x@y.z")).await,
            Err(TokenError::ProviderRejected)
        ));
    }

    /// A Graph outage must not be reported as a bad token, which would send
    /// the reader to Entra.
    #[tokio::test]
    async fn graph_not_answering_is_our_fault_and_says_so() {
        let (base, _) = stub_graph(StatusCode::SERVICE_UNAVAILABLE).await;
        let validator = validator_at(&[], &base);
        assert!(matches!(
            validator.validate(&graph_token(OUR_APP, "x@y.z")).await,
            Err(TokenError::ProviderUnavailable)
        ));
    }

    #[tokio::test]
    async fn the_allowlist_still_applies_after_graph_says_yes() {
        let (base, _) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&["jordan.example@example.net"], &base);
        assert!(
            validator
                .validate(&graph_token(OUR_APP, "jordan.example@example.net"))
                .await
                .is_ok()
        );
        assert!(matches!(
            validator
                .validate(&graph_token(OUR_APP, "somebody.else@example.net"))
                .await,
            Err(TokenError::SubjectNotAllowed)
        ));
    }

    #[tokio::test]
    async fn the_second_call_within_the_window_does_not_ask_graph_again() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let token = graph_token(OUR_APP, "jordan.example@example.net");
        for _ in 0..5 {
            assert!(validator.validate(&token).await.is_ok());
        }
        assert_eq!(
            hits.load(std::sync::atomic::Ordering::SeqCst),
            1,
            "five calls must cost one round trip"
        );
    }

    /// The other half, without which the test above is satisfied by a cache
    /// that never expires.
    #[tokio::test]
    async fn an_expired_entry_asks_graph_again() {
        let (base, hits) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let token = graph_token(OUR_APP, "jordan.example@example.net");
        assert!(validator.validate(&token).await.is_ok());

        // Age the entry rather than sleeping for the TTL.
        {
            let mut cache = validator.introspected.write().await;
            for entry in cache.values_mut() {
                entry.expires = Instant::now()
                    .checked_sub(Duration::from_secs(1))
                    .unwrap_or_else(Instant::now);
            }
        }
        assert!(validator.validate(&token).await.is_ok());
        assert_eq!(hits.load(std::sync::atomic::Ordering::SeqCst), 2);
    }

    /// **The window itself, not the mechanism that applies it.**
    ///
    /// `an_expired_entry_asks_graph_again` ages the entry by hand, so it passes
    /// against any TTL at all.
    ///
    /// The number is a security property. It is how long a revoked token keeps
    /// working, and it is ours to choose rather than the token's.
    #[tokio::test]
    async fn the_trusted_window_is_a_minute_and_not_whatever_it_drifts_to() {
        assert!(
            INTROSPECTION_TTL <= Duration::from_secs(120),
            "a revoked token would keep working for {INTROSPECTION_TTL:?}"
        );

        let (base, _) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        let before = Instant::now();
        assert!(
            validator
                .validate(&graph_token(OUR_APP, "jordan.example@example.net"))
                .await
                .is_ok()
        );
        let entry_expires = validator
            .introspected
            .read()
            .await
            .values()
            .map(|entry| entry.expires)
            .next()
            .expect("the call must have cached something");
        assert!(
            entry_expires <= before + Duration::from_secs(120),
            "an entry outlived the window the constant promises"
        );
    }

    /// A cache keyed by whatever a caller presents needs a ceiling as well as a
    /// clock, or it is a memory hole.
    #[tokio::test]
    async fn the_cache_never_exceeds_its_cap() {
        let (base, _) = stub_graph(StatusCode::OK).await;
        let validator = validator_at(&[], &base);
        for index in 0..INTROSPECTION_CACHE_CAP + 20 {
            let token = graph_token(OUR_APP, &format!("user{index}@example.net"));
            assert!(validator.validate(&token).await.is_ok());
        }
        assert!(
            validator.introspected.read().await.len() <= INTROSPECTION_CACHE_CAP,
            "cache grew past its cap"
        );
    }

    /// A bearer for this server, signed with a new key that `validator` then
    /// holds. `aud` is the bare client id, `iss` the v2.0 form and the header
    /// has no nonce.
    async fn signed_token(validator: &EntraValidator) -> String {
        let key = KeyPair::generate(KeySize::Rsa2048).unwrap();
        let header = serde_json::json!({"typ": "JWT", "alg": "RS256", "kid": "test-key"});
        let claims = serde_json::json!({
            "sub": "fixture-subject",
            "oid": "fixture-oid",
            "iss": ISSUER,
            "aud": OUR_APP,
            "azp": OUR_APP,
            "tid": "dir-id",
            "scp": MCP_API_SCOPE,
            "ver": "2.0",
            "preferred_username": "jordan.example@example.net",
            "exp": 4_102_444_800_u64,
        });
        let message = format!("{}.{}", b64url(&header), b64url(&claims));
        let mut signature = vec![0; key.public_modulus_len()];
        key.sign(
            &RSA_PKCS1_SHA256,
            &SystemRandom::new(),
            message.as_bytes(),
            &mut signature,
        )
        .unwrap();
        validator.cache.write().await.replace(KeyCache {
            issuer: ISSUER.to_owned(),
            keys: std::iter::once((
                "test-key".to_owned(),
                DecodingKey::from_rsa_der(key.public_key().as_ref()),
            ))
            .collect(),
            fetched_at: Instant::now(),
        });
        format!("{message}.{}", URL_SAFE_NO_PAD.encode(signature))
    }

    /// A validator that holds key `good`, fetched `age` ago, and whose Entra
    /// takes 300 ms to answer with `status` and key `new`.
    async fn validator_with_held_key(age: Duration, status: StatusCode) -> Arc<EntraValidator> {
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let base = format!("http://{}", listener.local_addr().unwrap());
        let answer = serde_json::json!({
            "issuer": ISSUER,
            "jwks_uri": format!("{base}/keys"),
            "keys": [{"kty": "RSA", "kid": "new", "n": "AQAB", "e": "AQAB"}],
        });
        let app = axum::Router::new().fallback(move || async move {
            tokio::time::sleep(Duration::from_millis(300)).await;
            (status, axum::Json(answer))
        });
        tokio::spawn(async move { axum::serve(listener, app).await });
        let mut validator = validator(&[]);
        Arc::get_mut(&mut validator).unwrap().authority = base;
        *validator.cache.write().await = Some(KeyCache {
            issuer: ISSUER.to_owned(),
            keys: HashMap::from([("good".to_owned(), DecodingKey::from_secret(b"k"))]),
            fetched_at: Instant::now().checked_sub(age).unwrap(),
        });
        validator
    }

    #[tokio::test]
    async fn requests_wait_for_the_key_fetch_even_if_its_caller_leaves() {
        let validator = validator_with_held_key(JWKS_TTL, StatusCode::OK).await;
        let first =
            tokio::time::timeout(Duration::from_millis(100), validator.key_and_issuer("new")).await;
        assert!(first.is_err(), "the first caller must leave early");
        assert!(validator.key_and_issuer("new").await.is_ok());
        assert!(matches!(
            validator.key_and_issuer("good").await,
            Err(TokenError::UnknownKey)
        ));
    }

    #[tokio::test]
    async fn a_held_key_survives_an_entra_outage_until_the_maximum_age() {
        let down = StatusCode::SERVICE_UNAVAILABLE;
        let validator = validator_with_held_key(JWKS_TTL, down).await;
        for _ in 0..2 {
            assert!(validator.key_and_issuer("good").await.is_ok());
        }
        let validator = validator_with_held_key(JWKS_MAX_AGE, down).await;
        assert!(matches!(
            validator.key_and_issuer("good").await,
            Err(TokenError::ProviderUnavailable)
        ));
    }

    #[test]
    fn a_second_tenant_member_is_refused_by_the_allowlist_and_told_why() {
        // The whole decision rather than the predicate: `authorize` is what `validate` calls once a signature has
        // verified, so this exercises the door itself.
        let jordan = validator(&["jordan@example.net"]);

        let his = jordan.authorize(
            tenant_claims("his-sub", Some("jordan@example.net")),
            &issuers(),
        );
        assert_eq!(
            his.map(|identity| identity.subject).ok(),
            Some("his-sub".to_owned()),
            "the allowlisted account must still pass"
        );

        let colleague = jordan.authorize(
            tenant_claims("colleague-sub", Some("colleague@example.net")),
            &issuers(),
        );
        assert!(
            matches!(colleague, Err(TokenError::SubjectNotAllowed)),
            "a well-formed token from the same tenant must be refused, and \
             named as an allowlist refusal rather than a generic rejection: {colleague:?}"
        );
    }

    #[test]
    fn an_empty_allowlist_admits_the_whole_tenant_which_is_why_boot_warns() {
        // Documented fail-open, matching the client_ids convention. It is a
        // real state and it is the reason Config::from_env warns.
        let open = validator(&[]);
        assert!(
            open.authorize(
                tenant_claims("anybody", Some("anybody@example.net")),
                &issuers()
            )
            .is_ok()
        );
    }

    #[test]
    fn the_real_token_shape_matches_on_upn_because_nothing_else_is_populated() {
        // Entra's v1.0 Graph tokens carry
        // `upn` and leave `preferred_username` and `email` null, so `upn` is
        // the only one of the four fields the allowlist can match on in
        // production. Every other test here sets `preferred_username`, which
        // no real token has, so dropping `upn` from `subject_is_allowed` would
        // leave the suite green and refuse everyone.
        //
        // `oid` and `unique_name` are also present on that token and `Claims`
        // parses neither, so an allowlist written with an object id would look
        // configured and match nothing.
        let jordan = validator(&["jordan.example@example.net"]);
        let mut real = tenant_claims("his-sub", None);
        real.upn = Some("jordan.example@example.net".to_owned());
        assert!(
            jordan.authorize(real, &issuers()).is_ok(),
            "the only populated identity claim on a v1.0 Graph token must match"
        );

        let mut colleague = tenant_claims("colleague-sub", None);
        colleague.upn = Some("someone.else@example.net".to_owned());
        assert!(matches!(
            jordan.authorize(colleague, &issuers()),
            Err(TokenError::SubjectNotAllowed)
        ));
    }

    #[test]
    fn a_subject_can_be_listed_before_anybody_has_ever_signed_in() {
        // Nobody can write their own `sub` down in advance, so a list that
        // accepted only subjects could never be populated. Both forms match.
        let by_upn = validator(&["jordan@example.net"]);
        assert!(
            by_upn
                .authorize(
                    tenant_claims("unknown-sub", Some("jordan@example.net")),
                    &issuers()
                )
                .is_ok()
        );

        let by_sub = validator(&["his-sub"]);
        assert!(
            by_sub
                .authorize(
                    tenant_claims("his-sub", Some("jordan@example.net")),
                    &issuers()
                )
                .is_ok(),
            "tightening the list to a subject after first sign-in must keep working"
        );
        assert!(
            matches!(
                by_sub.authorize(
                    tenant_claims("other-sub", Some("jordan@example.net")),
                    &issuers()
                ),
                Err(TokenError::SubjectNotAllowed)
            ),
            "once listed by subject, a matching UPN on a different subject must not pass"
        );
    }

    #[test]
    fn a_padded_claim_still_matches_rather_than_locking_him_out() {
        // Entra is not obliged to hand back an unpadded claim. Getting this
        // wrong refuses a listed account, which is safe and undiagnosable from
        // the outside: the 403 says the same thing either way.
        let jordan = validator(&["jordan@example.net"]);
        assert!(
            jordan
                .authorize(
                    tenant_claims("s", Some("  jordan@example.net  ")),
                    &issuers()
                )
                .is_ok()
        );
    }

    #[test]
    fn allowlist_matching_ignores_case_on_both_sides() {
        let mixed = validator(&["Jordan@Example.Net"]);
        assert!(
            mixed
                .authorize(tenant_claims("s", Some("JORDAN@example.NET")), &issuers())
                .is_ok()
        );
    }

    #[test]
    fn the_allowlist_does_not_replace_any_check_that_was_already_there() {
        // A listed account still has to clear the tenant, the client binding
        // and the scope. Widening one check by adding another is the failure
        // this asserts against.
        let jordan = validator(&["jordan@example.net"]);

        let mut wrong_tenant = tenant_claims("s", Some("jordan@example.net"));
        wrong_tenant.tid = "somebody-elses-directory".to_owned();
        assert!(matches!(
            jordan.authorize(wrong_tenant, &issuers()),
            Err(TokenError::WrongTenant)
        ));

        // `azp`, not `appid`. A v2.0 token carries the client in `azp` and leaves
        // `appid` absent, so tampering with `appid` alone leaves `azp` ours and
        // the token legitimately passes.
        let mut wrong_app = tenant_claims("s", Some("jordan@example.net"));
        wrong_app.azp = Some("99999999-9999-9999-9999-999999999999".to_owned());
        assert!(matches!(
            jordan.authorize(wrong_app, &issuers()),
            Err(TokenError::WrongClient)
        ));

        let mut no_api_scope = tenant_claims("s", Some("jordan@example.net"));
        no_api_scope.scp = "some.other.scope".to_owned();
        assert!(matches!(
            jordan.authorize(no_api_scope, &issuers()),
            Err(TokenError::MissingScope)
        ));
    }

    #[test]
    fn only_the_issuer_the_discovery_document_names_is_accepted() {
        // Graph tokens carry the sts.windows.net form; they never get this
        // far.
        assert_eq!(
            accepted_issuers(ISSUER),
            vec!["https://login.microsoftonline.com/dir-id/v2.0".to_owned()]
        );
        assert!(
            !accepted_issuers(ISSUER)
                .iter()
                .any(|issuer| issuer.contains("sts.windows.net")),
            "reintroducing the v1.0 issuer would accept a token this server cannot validate"
        );
    }

    /// A Graph token still cannot pass the **local** path, which is what keeps
    /// the two disjoint. It is the audience that refuses it.
    #[test]
    fn a_graph_token_cannot_pass_the_local_path() {
        let open = validator(&[]);
        assert!(matches!(
            open.authorize(graph_claims(), &issuers()),
            Err(TokenError::WrongAudience)
        ));
    }

    /// Both reasons are written for somebody holding the log and not the
    /// source, and the distinction between them is the point: one sends the
    /// reader to the token, the other sends them to us.
    #[test]
    fn the_two_provider_reasons_say_whose_fault_it_is() {
        assert_eq!(
            rejection_reason(TokenError::ProviderRejected),
            "Microsoft Graph refused this token: expired, revoked, or not for this tenant"
        );
        assert_eq!(
            rejection_reason(TokenError::ProviderUnavailable),
            "Microsoft Graph did not answer; this is our dependency failing, not the token"
        );
    }

    #[test]
    fn an_id_token_is_not_a_bearer_even_though_it_is_audienced_to_us() {
        // The classic confusion, and it clears every other check here: an ID
        // token carries this client id in `aud`, the right issuer and the right
        // tenant. Only the absence of `scp` separates it from an access token.
        let open = validator(&[]);
        let mut id_token = tenant_claims("his-sub", Some("jordan.example@example.net"));
        id_token.scp = String::new();
        assert!(matches!(
            open.authorize(id_token, &issuers()),
            Err(TokenError::MissingScope)
        ));
    }

    #[test]
    fn the_audience_check_does_not_admit_anything_else() {
        let open = validator(&[]);

        let mut foreign_app = tenant_claims("s", None);
        foreign_app.aud = Audience::One("99999999-9999-9999-9999-999999999999".to_owned());
        assert!(matches!(
            open.authorize(foreign_app, &issuers()),
            Err(TokenError::WrongAudience)
        ));

        // A token audienced to us **and to somebody else** is refused. It is
        // valid at that other resource too, and this tenant issues no such
        // token, so accepting it buys nothing and widens what a stolen one
        // reaches.
        let mut shared = tenant_claims("s", None);
        shared.aud = Audience::Many(vec![
            "99999999-9999-9999-9999-999999999999".to_owned(),
            OUR_APP.to_owned(),
        ]);
        assert!(matches!(
            open.authorize(shared, &issuers()),
            Err(TokenError::WrongAudience)
        ));

        // A single-element list is the same token as `One` and is accepted.
        let mut only_us = tenant_claims("s", None);
        only_us.aud = Audience::Many(vec![OUR_APP.to_owned()]);
        assert!(open.authorize(only_us, &issuers()).is_ok());

        let mut empty = tenant_claims("s", None);
        empty.aud = Audience::Many(Vec::new());
        assert!(matches!(
            open.authorize(empty, &issuers()),
            Err(TokenError::WrongAudience)
        ));

        let mut none = tenant_claims("s", None);
        none.aud = Audience::None;
        assert!(matches!(
            open.authorize(none, &issuers()),
            Err(TokenError::WrongAudience)
        ));
    }

    /// `EntraValidator::new` builds two lists and they are not the same list.
    /// `M365_MCP_DCR_CLIENT_ID` names which application clients may register
    /// as, which is a fact about clients; the audience a bearer may carry is a
    /// fact about this resource. Merging them makes a second application's own
    /// token a valid bearer here, and it is invisible in this deployment
    /// because the two ids are equal by default, `Config::from_env` falling
    /// back to `client_id`.
    /// An unconfigured server must refuse every bearer rather than accept one
    /// from any application in the tenant.
    ///
    /// `Config::from_env` permits a missing `M365_MCP_CLIENT_ID`, and
    /// `config::tests::missing_client_id_is_valid_configuration` asserts it, so
    /// this state is reachable by configuration rather than only in theory.
    ///
    /// With no client id, `resource_audiences` is also empty, so the audience
    /// check alone would refuse and hide a fail-open client check. That is why
    /// this is asserted on `client_is_bound` directly as well as through
    /// `authorize`.
    #[test]
    fn an_unconfigured_client_id_refuses_every_bearer_rather_than_any_app() {
        assert!(
            !client_is_bound(&[], &tenant_claims("s", None)),
            "an empty client_ids must bind nothing"
        );

        let unconfigured = EntraValidator {
            graph: GraphClient::with_base_url("http://127.0.0.1:1/v1.0"),
            introspected: RwLock::new(HashMap::new()),
            tenant: "dir-id".to_owned(),
            authority: String::new(),
            resource_audiences: vec![OUR_APP.to_owned()],
            client_ids: Vec::new(),
            allowed_subjects: Vec::new(),
            http: reqwest::Client::new(),
            cache: RwLock::new(None),
            refresh_gate: tokio::sync::Mutex::new(None),
            introspections: Introspections::new(),
        };
        assert!(matches!(
            unconfigured.authorize(tenant_claims("s", None), &issuers()),
            Err(TokenError::WrongClient)
        ));
    }

    #[test]
    fn the_dcr_client_id_is_never_an_accepted_audience() {
        let mut cfg = Config::new(
            "https://m365.example",
            "00000001-0000-4000-8000-000000000001",
            "127.0.0.1:0".parse().unwrap(),
        )
        .unwrap();
        cfg.client_id = Some(OUR_APP.to_owned());
        cfg.dcr_client_id = Some(OTHER_APP.to_owned());
        let validator = EntraValidator::new(&cfg);

        assert_eq!(validator.resource_audiences, vec![OUR_APP.to_owned()]);
        assert!(
            validator.client_ids.contains(&OTHER_APP.to_owned()),
            "the DCR id stays bindable as azp; only the audience narrows"
        );

        // A token that other application issued to itself, presented here.
        let mut theirs = tenant_claims("s", None);
        theirs.aud = Audience::One(OTHER_APP.to_owned());
        theirs.azp = Some(OTHER_APP.to_owned());
        assert!(matches!(
            validator.authorize(theirs, &issuers()),
            Err(TokenError::WrongAudience)
        ));
    }

    #[test]
    fn a_foreign_issuer_is_refused_however_it_is_dressed() {
        let open = validator(&[]);
        for iss in [
            "https://sts.windows.net/dir-id/",
            "https://login.microsoftonline.com.attacker.example/dir-id/v2.0",
            "https://attacker.example/dir-id/v2.0",
            "https://login.microsoftonline.com/somebody-elses-directory/v2.0",
        ] {
            let mut claims = tenant_claims("s", None);
            claims.iss = iss.to_owned();
            assert!(
                matches!(
                    open.authorize(claims, &issuers()),
                    Err(TokenError::WrongIssuer)
                ),
                "{iss} must not be accepted"
            );
        }
    }

    #[test]
    fn every_token_error_has_a_reason_and_no_two_share_one() {
        // The log line is only useful if it distinguishes. The match is
        // exhaustive, so a new variant cannot compile without a reason; this
        // adds that no two collapse into the same string.
        let reasons = [
            rejection_reason(TokenError::Malformed),
            rejection_reason(TokenError::UnknownKey),
            rejection_reason(TokenError::Rejected),
            rejection_reason(TokenError::WrongIssuer),
            rejection_reason(TokenError::WrongAudience),
            rejection_reason(TokenError::WrongTenant),
            rejection_reason(TokenError::WrongClient),
            rejection_reason(TokenError::MissingScope),
            rejection_reason(TokenError::SubjectNotAllowed),
            rejection_reason(TokenError::ProviderRejected),
            rejection_reason(TokenError::Throttled),
            rejection_reason(TokenError::ProviderUnavailable),
        ];
        for reason in reasons {
            assert!(!reason.is_empty());
        }
        let mut unique = reasons.to_vec();
        unique.sort_unstable();
        unique.dedup();
        assert_eq!(unique.len(), reasons.len(), "two rejections share a reason");
    }

    #[test]
    fn issuer_must_name_the_same_directory_as_tid() {
        assert!(issuer_matches_tenant(
            "https://login.microsoftonline.com/directory-id/v2.0",
            "directory-id"
        ));
        assert!(!issuer_matches_tenant(
            "https://login.microsoftonline.com/attacker/v2.0",
            "directory-id"
        ));
    }
}
