//! Durable streamable-HTTP sessions backed by rmcp's `LocalSessionManager`.
//!
//! Three things live here because they have to agree about which sessions
//! exist: the cap, admission of new sessions, and who owns each one.

use std::collections::HashMap;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};
use std::time::Duration;

use axum::body::Body;
use axum::extract::State;
use axum::http::{HeaderValue, Method, Request, StatusCode, header};
use axum::middleware::Next;
use axum::response::{IntoResponse, Response};
use futures::Stream;
use rmcp::model::{ClientJsonRpcMessage, ServerJsonRpcMessage};
use rmcp::transport::streamable_http_server::session::{
    RestoreOutcome, ServerSseMessage, SessionId, SessionManager,
    local::{LocalSessionManager, LocalSessionManagerError, SessionTransport},
};
use tracing::{info, warn};

pub const MAX_SESSIONS: usize = 2048;
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
pub const SESSION_KEEP_ALIVE: Duration = Duration::from_secs(30 * 60);
/// What a client refused a new session is told to wait. Dead sessions are
/// reclaimed on the next admission, so a refusal means the cap is genuinely
/// held by live sessions and only an idle timeout frees one.
pub const OVERLOAD_RETRY_AFTER_SECS: u64 = 30;

const SESSION_HEADER: &str = "mcp-session-id";

#[derive(Debug)]
pub enum CappedSessionError {
    Inner(LocalSessionManagerError),
    CapReached,
}

impl std::fmt::Display for CappedSessionError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Inner(error) => write!(formatter, "inner session manager error: {error}"),
            Self::CapReached => write!(
                formatter,
                "session cap reached ({MAX_SESSIONS} sessions active); try again later"
            ),
        }
    }
}

impl std::error::Error for CappedSessionError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Inner(error) => Some(error),
            Self::CapReached => None,
        }
    }
}

impl From<LocalSessionManagerError> for CappedSessionError {
    fn from(error: LocalSessionManagerError) -> Self {
        Self::Inner(error)
    }
}

impl From<CappedSessionError> for std::io::Error {
    fn from(error: CappedSessionError) -> Self {
        Self::other(error.to_string())
    }
}

struct Live {
    /// True once the session's worker transport has been dropped, which
    /// cancels the worker.
    worker_gone: Box<dyn Fn() -> bool + Send + Sync>,
    owner: Option<String>,
}

/// `LocalSessionManager` with a strict cap, reclamation of sessions whose
/// worker has exited, admission ahead of the transport, and the owner of each
/// session recorded beside it.
///
/// **Why reclamation is here and not in rmcp.** rmcp closes a session in a task
/// of its own after the worker has exited. Until that task has run, the dead
/// handle would count against the cap and answer a request with a 500.
pub struct CappedSessionManager {
    inner: LocalSessionManager,
    limit: usize,
    /// Serialises admission and creation, so a count and the slot it grants
    /// are one step.
    gate: tokio::sync::Mutex<()>,
    live: Mutex<HashMap<SessionId, Live>>,
    /// Admissions granted whose request is still in the transport. The ones
    /// whose session does not exist yet are counted against the cap alongside
    /// live sessions, so concurrent `initialize`s cannot all pass the check and
    /// then all create.
    slots: Mutex<Slots>,
}

/// Admissions not yet released, split by whether their session exists yet.
///
/// **A created session is counted once.** It is live before the initialize
/// response has been written, so creation moves its reservation to
/// `converted`, which admission does not count.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
struct Slots {
    /// Admitted, session not created yet: counted against the cap.
    reserved: usize,
    /// Admitted, session created and so already counted as live.
    converted: usize,
}

impl CappedSessionManager {
    pub fn new() -> Self {
        Self::with_limits(MAX_SESSIONS, SESSION_KEEP_ALIVE)
    }

    pub fn with_limits(limit: usize, keep_alive: Duration) -> Self {
        let mut inner = LocalSessionManager::default();
        inner.session_config.keep_alive = Some(keep_alive);
        // The default keeps every finished answer in memory for a minute.
        inner.session_config.completed_cache_ttl = std::time::Duration::ZERO;
        Self {
            inner,
            limit,
            gate: tokio::sync::Mutex::new(()),
            live: Mutex::new(HashMap::new()),
            slots: Mutex::new(Slots::default()),
        }
    }

    /// A poisoned lock still holds a consistent map: every critical section is
    /// a single insert, remove or field write. Recovering it keeps ownership
    /// checks working, where giving up would turn every session `Unknown`.
    fn slots(&self) -> MutexGuard<'_, Slots> {
        self.slots.lock().unwrap_or_else(PoisonError::into_inner)
    }

    fn live(&self) -> MutexGuard<'_, HashMap<SessionId, Live>> {
        self.live.lock().unwrap_or_else(PoisonError::into_inner)
    }

    fn register(&self, id: &SessionId, transport: &SessionTransport) {
        let token = transport.cancel_token();
        self.live().insert(
            id.clone(),
            Live {
                worker_gone: Box::new(move || token.is_cancelled()),
                owner: None,
            },
        );
    }

    /// Closes every session whose worker has already exited.
    async fn reap(&self) {
        let dead = self
            .live()
            .iter()
            .filter(|(_, session)| (session.worker_gone)())
            .map(|(id, _)| id.clone())
            .collect::<Vec<_>>();
        for id in dead {
            let closed = self.inner.close_session(&id).await;
            // Only once the transport has let go of it; see `close_session`.
            self.live().remove(&id);
            if let Err(error) = closed {
                warn!(%error, "failed to close a session whose worker had exited");
            } else {
                info!("reclaimed a session whose worker had exited");
            }
        }
    }

    async fn count(&self) -> usize {
        self.inner.sessions.read().await.len()
    }

    /// Reserves room for one new session, or refuses when the cap is held.
    /// The reservation lasts until the returned guard drops.
    pub async fn admit(self: &Arc<Self>) -> Option<Admission> {
        let _gate = self.gate.lock().await;
        self.reap().await;
        let live = self.count().await;
        let reserved = self.slots().reserved;
        if live.saturating_add(reserved) >= self.limit {
            warn!(
                live,
                reserved,
                limit = self.limit,
                "session cap reached; refusing a new session"
            );
            return None;
        }
        self.slots().reserved += 1;
        Some(Admission(Arc::clone(self)))
    }

    /// Records the creator of a freshly issued session. The first binding
    /// wins, and a session that is no longer live records nothing, so the
    /// table can never describe more sessions than exist.
    pub fn bind_owner(&self, session_id: &str, subject: &str) {
        if let Some(session) = self.live().get_mut(session_id)
            && session.owner.is_none()
        {
            session.owner = Some(subject.to_owned());
        }
    }

    /// `Unknown` only for an id that is not a live session, which the
    /// transport answers with 404. A live session with no recorded owner is
    /// `Foreign`: nobody may use a session this server cannot attribute.
    pub fn check_owner(&self, session_id: &str, subject: &str) -> OwnerCheck {
        match self.live().get(session_id) {
            None => OwnerCheck::Unknown,
            Some(session) if session.owner.as_deref() == Some(subject) => OwnerCheck::Owned,
            Some(_) => OwnerCheck::Foreign,
        }
    }
}

impl Default for CappedSessionManager {
    fn default() -> Self {
        Self::new()
    }
}

/// A reserved slot for a session being created. Dropped once the transport
/// has answered, by which time the session, if any, is counted as live.
pub struct Admission(Arc<CappedSessionManager>);

impl Drop for Admission {
    fn drop(&mut self) {
        // Whichever admission drops, one outstanding admission is gone: a
        // created one if any session was created, else a pending one. The
        // pairing is by count, not by identity, and the count is what the cap
        // reads.
        let mut slots = self.0.slots();
        if slots.converted > 0 {
            slots.converted -= 1;
        } else {
            slots.reserved = slots.reserved.saturating_sub(1);
        }
    }
}

/// Admits a request that would create a session, or answers 503 with a
/// `Retry-After`. rmcp would answer the cap with a generic 500, which a
/// client cannot tell apart from a server fault and has no reason to retry.
pub async fn admit_new_sessions(
    State(sessions): State<Arc<CappedSessionManager>>,
    request: Request<Body>,
    next: Next,
) -> Response {
    if request.method() != Method::POST || request.headers().contains_key(SESSION_HEADER) {
        return next.run(request).await;
    }
    let Some(admission) = sessions.admit().await else {
        let mut response = (
            StatusCode::SERVICE_UNAVAILABLE,
            "too many active MCP sessions; retry later\n",
        )
            .into_response();
        response.headers_mut().insert(
            header::RETRY_AFTER,
            HeaderValue::from(OVERLOAD_RETRY_AFTER_SECS),
        );
        return response;
    };
    let response = next.run(request).await;
    drop(admission);
    response
}

impl SessionManager for CappedSessionManager {
    type Error = CappedSessionError;
    type Transport = SessionTransport;

    async fn create_session(&self) -> Result<(SessionId, Self::Transport), Self::Error> {
        let _gate = self.gate.lock().await;
        self.reap().await;
        let count = self.count().await;
        if count >= self.limit {
            // Only reachable by a caller that skipped `admit`; kept so the cap
            // holds for every path into the transport, not only the one routed.
            warn!(count, limit = self.limit, "session cap reached");
            return Err(CappedSessionError::CapReached);
        }
        let (id, transport) = self.inner.create_session().await?;
        self.register(&id, &transport);
        // Still under the gate, so `admit` never sees this session both live
        // and reserved.
        let mut slots = self.slots();
        if slots.reserved > 0 {
            slots.reserved -= 1;
            slots.converted += 1;
        }
        drop(slots);
        Ok((id, transport))
    }

    async fn initialize_session(
        &self,
        id: &SessionId,
        message: ClientJsonRpcMessage,
    ) -> Result<ServerJsonRpcMessage, Self::Error> {
        Ok(self.inner.initialize_session(id, message).await?)
    }

    /// The owner is forgotten only after the inner close has completed. The
    /// inner close waits on the session map's write lock, and dropping the
    /// owner first opened a window in which another subject's request read
    /// `Unknown`, passed `bearer_auth`, and reached a session the transport
    /// still held. The lock guarding the owner is never held across an await.
    async fn close_session(&self, id: &SessionId) -> Result<(), Self::Error> {
        let closed = self.inner.close_session(id).await;
        self.live().remove(id);
        Ok(closed?)
    }

    /// Reaps first, so a session whose worker is gone is a 404 that tells the
    /// client to re-initialize, rather than a 500 from a dead channel.
    async fn has_session(&self, id: &SessionId) -> Result<bool, Self::Error> {
        self.reap().await;
        Ok(self.inner.has_session(id).await?)
    }

    async fn create_stream(
        &self,
        id: &SessionId,
        message: ClientJsonRpcMessage,
    ) -> Result<impl Stream<Item = ServerSseMessage> + Send + Sync + 'static, Self::Error> {
        Ok(self.inner.create_stream(id, message).await?)
    }

    async fn accept_message(
        &self,
        id: &SessionId,
        message: ClientJsonRpcMessage,
    ) -> Result<(), Self::Error> {
        Ok(self.inner.accept_message(id, message).await?)
    }

    async fn create_standalone_stream(
        &self,
        id: &SessionId,
    ) -> Result<impl Stream<Item = ServerSseMessage> + Send + Sync + 'static, Self::Error> {
        Ok(self.inner.create_standalone_stream(id).await?)
    }

    async fn resume(
        &self,
        id: &SessionId,
        last_event_id: String,
    ) -> Result<impl Stream<Item = ServerSseMessage> + Send + Sync + 'static, Self::Error> {
        Ok(self.inner.resume(id, last_event_id).await?)
    }

    async fn restore_session(
        &self,
        id: SessionId,
    ) -> Result<RestoreOutcome<Self::Transport>, Self::Error> {
        let outcome = self.inner.restore_session(id.clone()).await?;
        if let RestoreOutcome::Restored(transport) = &outcome {
            self.register(&id, transport);
        }
        Ok(outcome)
    }
}

#[derive(Debug, PartialEq, Eq)]
pub enum OwnerCheck {
    /// Not a live session: never issued, closed, or reclaimed. The transport
    /// answers it with 404, which is what tells a client to re-initialize.
    Unknown,
    Owned,
    Foreign,
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {
    use super::*;
    use tower::ServiceExt;

    fn transport(manager: Arc<CappedSessionManager>) -> axum::Router {
        use rmcp::transport::streamable_http_server::{
            StreamableHttpServerConfig, StreamableHttpService,
        };
        let graph = crate::graph::GraphClient::new();
        axum::Router::new().nest_service(
            "/mcp",
            StreamableHttpService::new(
                move || Ok(crate::mcp::M365McpService::new(graph.clone())),
                manager,
                StreamableHttpServerConfig::default(),
            ),
        )
    }

    /// The transport behind admission, the way `main` mounts it.
    fn admitted(manager: &Arc<CappedSessionManager>) -> axum::Router {
        transport(Arc::clone(manager)).layer(axum::middleware::from_fn_with_state(
            Arc::clone(manager),
            admit_new_sessions,
        ))
    }

    fn post(body: &serde_json::Value) -> Request<Body> {
        Request::builder()
            .method(Method::POST)
            .uri("/mcp")
            .header(header::HOST, "localhost")
            .header(header::CONTENT_TYPE, "application/json")
            .header(header::ACCEPT, "application/json, text/event-stream")
            .body(Body::from(body.to_string()))
            .unwrap()
    }

    fn initialize() -> serde_json::Value {
        serde_json::json!({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "test-client", "version": "1.0.0"}
            }
        })
    }

    fn tools_list() -> serde_json::Value {
        serde_json::json!({"jsonrpc":"2.0","id":2,"method":"tools/list"})
    }

    #[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
    const LONG: Duration = Duration::from_secs(3600);

    /// On the bare transport with no admission in front:
    /// the manager itself must not leak. See [`CappedSessionManager`].
    #[tokio::test]
    async fn a_session_less_request_that_is_not_initialize_does_not_burn_a_slot() {
        let app = transport(Arc::new(CappedSessionManager::new()));
        for _ in 0..MAX_SESSIONS {
            let response = app.clone().oneshot(post(&tools_list())).await.unwrap();
            assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        }
        let response = app.oneshot(post(&initialize())).await.unwrap();
        assert_eq!(
            response.status(),
            StatusCode::OK,
            "a fresh initialize must still be admitted"
        );
    }

    /// The `_meta` keys of protocol 2026-07-28 select rmcp's session-less path
    /// whatever version they name, and a call there would run outside session
    /// admission and ownership. `server/discover` must look unknown, so that
    /// probing clients fall back to `initialize`. No refusal ends a session.
    #[tokio::test]
    async fn a_request_of_the_session_less_protocol_is_refused() {
        let manager = Arc::new(CappedSessionManager::new());
        let app = transport(Arc::clone(&manager));
        let created = app.clone().oneshot(post(&initialize())).await.unwrap();
        let session = created.headers()[SESSION_HEADER].clone();
        manager.bind_owner(session.to_str().unwrap(), "alice");

        for (method, version, status, code) in [
            ("server/discover", "2026-07-28", 404, -32601),
            ("server/discover", "2025-11-25", 404, -32601),
            ("tools/list", "2026-07-28", 400, -32022),
            ("tools/list", "2025-11-25", 400, -32022),
            ("tools/call", "2026-07-28", 400, -32022),
            ("tools/call", "2025-11-25", 400, -32022),
            ("tools/call", "2025-06-18", 400, -32022),
        ] {
            for in_session in [false, true] {
                let mut request = post(&serde_json::json!({
                    "jsonrpc": "2.0",
                    "id": 1,
                    "method": method,
                    "params": {"name": "whoami", "arguments": {}, "_meta": {
                        "io.modelcontextprotocol/protocolVersion": version,
                        "io.modelcontextprotocol/clientInfo": {"name": "test-client", "version": "1.0.0"},
                        "io.modelcontextprotocol/clientCapabilities": {}
                    }}
                }));
                let headers = request.headers_mut();
                headers.insert("mcp-protocol-version", HeaderValue::from_static(version));
                headers.insert("mcp-method", HeaderValue::from_static(method));
                headers.insert("mcp-name", HeaderValue::from_static("whoami"));
                if in_session {
                    headers.insert(SESSION_HEADER, session.clone());
                }
                let response = app.clone().oneshot(request).await.unwrap();
                let answered = response.status();
                let body = axum::body::to_bytes(response.into_body(), 1 << 20)
                    .await
                    .unwrap();
                let body = String::from_utf8_lossy(&body);
                assert_eq!(answered, status, "{method} {version}: {body}");
                let body: serde_json::Value = serde_json::from_str(&body).unwrap();
                assert_eq!(body["error"]["code"], code, "{method} {version}: {body}");
            }
        }

        assert_eq!(
            manager.check_owner(session.to_str().unwrap(), "alice"),
            OwnerCheck::Owned
        );
        let mut request = post(&tools_list());
        request.headers_mut().insert(SESSION_HEADER, session);
        let response = app.oneshot(request).await.unwrap();
        assert_eq!(response.status(), StatusCode::OK);
    }

    #[tokio::test]
    async fn a_full_server_answers_503_with_retry_after_rather_than_500() {
        let manager = Arc::new(CappedSessionManager::with_limits(2, LONG));
        let app = admitted(&manager);
        for _ in 0..2 {
            let response = app.clone().oneshot(post(&initialize())).await.unwrap();
            assert_eq!(response.status(), StatusCode::OK);
        }
        let refused = app.clone().oneshot(post(&initialize())).await.unwrap();
        assert_eq!(refused.status(), StatusCode::SERVICE_UNAVAILABLE);
        assert_eq!(
            refused.headers().get(header::RETRY_AFTER),
            Some(&HeaderValue::from(OVERLOAD_RETRY_AFTER_SECS)),
            "a 503 must say when to come back"
        );
        assert_eq!(manager.count().await, 2);
        assert_eq!(*manager.slots(), Slots::default());
    }

    /// Every contender passes a naive `len() < cap` check before any of them
    /// inserts, which is why admission counts reservations and not only live
    /// sessions. No 500 may appear: a loser is told to retry, not that the
    /// server failed.
    #[tokio::test(flavor = "multi_thread", worker_threads = 4)]
    async fn concurrent_initializes_never_exceed_the_cap() {
        const LIMIT: usize = 4;
        const CONTENDERS: usize = 32;
        let manager = Arc::new(CappedSessionManager::with_limits(LIMIT, LONG));
        let app = admitted(&manager);
        let barrier = Arc::new(tokio::sync::Barrier::new(CONTENDERS));
        let tasks = (0..CONTENDERS)
            .map(|_| {
                let app = app.clone();
                let barrier = Arc::clone(&barrier);
                tokio::spawn(async move {
                    barrier.wait().await;
                    app.oneshot(post(&initialize())).await.unwrap().status()
                })
            })
            .collect::<Vec<_>>();
        let mut statuses = Vec::new();
        for task in tasks {
            statuses.push(task.await.unwrap());
        }
        let ok = statuses.iter().filter(|s| **s == StatusCode::OK).count();
        let refused = statuses
            .iter()
            .filter(|s| **s == StatusCode::SERVICE_UNAVAILABLE)
            .count();
        assert_eq!(ok, LIMIT, "statuses: {statuses:?}");
        assert_eq!(refused, CONTENDERS - LIMIT, "statuses: {statuses:?}");
        assert!(manager.count().await <= LIMIT);
    }

    /// Idle sessions come back through rmcp's own keep-alive: the worker
    /// times out, the served session ends, and `close_session` runs.
    #[tokio::test]
    async fn an_idle_session_is_reclaimed_and_its_slot_reused() {
        let manager = Arc::new(CappedSessionManager::with_limits(
            1,
            Duration::from_millis(200),
        ));
        let app = admitted(&manager);
        let first = app.clone().oneshot(post(&initialize())).await.unwrap();
        assert_eq!(first.status(), StatusCode::OK);
        let full = app.clone().oneshot(post(&initialize())).await.unwrap();
        assert_eq!(full.status(), StatusCode::SERVICE_UNAVAILABLE);

        let deadline = tokio::time::Instant::now() + Duration::from_secs(5);
        loop {
            tokio::time::sleep(Duration::from_millis(50)).await;
            let status = app
                .clone()
                .oneshot(post(&initialize()))
                .await
                .unwrap()
                .status();
            if status == StatusCode::OK {
                break;
            }
            assert_eq!(status, StatusCode::SERVICE_UNAVAILABLE);
            assert!(
                tokio::time::Instant::now() < deadline,
                "an idle session was never reclaimed"
            );
        }
    }

    /// A session whose worker is gone must read as absent, so a client
    /// presenting its id gets the 404 that means "initialize again" and not a
    /// 500 from a closed channel.
    #[tokio::test]
    async fn a_session_whose_worker_exited_is_a_404_not_a_500() {
        let manager = Arc::new(CappedSessionManager::new());
        let (id, worker) = manager.create_session().await.unwrap();
        drop(worker);
        let mut request = post(&tools_list());
        request
            .headers_mut()
            .insert(SESSION_HEADER, HeaderValue::from_str(&id).unwrap());
        request.headers_mut().insert(
            "mcp-protocol-version",
            HeaderValue::from_static("2025-06-18"),
        );
        let response = admitted(&manager).oneshot(request).await.unwrap();
        assert_eq!(response.status(), StatusCode::NOT_FOUND);
        assert_eq!(manager.count().await, 0);
    }

    #[tokio::test]
    async fn a_session_belongs_only_to_the_subject_that_created_it() {
        let manager = CappedSessionManager::new();
        let (id, _worker) = manager.create_session().await.unwrap();
        manager.bind_owner(&id, "jordan");
        assert_eq!(manager.check_owner(&id, "jordan"), OwnerCheck::Owned);
        assert_eq!(manager.check_owner(&id, "casey"), OwnerCheck::Foreign);
    }

    /// The first binding wins. A later one can only come from a bug, and
    /// letting it through would hand an existing session to its second caller.
    #[tokio::test]
    async fn a_session_cannot_be_rebound_to_another_subject() {
        let manager = CappedSessionManager::new();
        let (id, _worker) = manager.create_session().await.unwrap();
        manager.bind_owner(&id, "jordan");
        manager.bind_owner(&id, "casey");
        assert_eq!(manager.check_owner(&id, "jordan"), OwnerCheck::Owned);
        assert_eq!(manager.check_owner(&id, "casey"), OwnerCheck::Foreign);
    }

    /// The middleware lets `Unknown` through to the transport, so a live
    /// session nobody owns must read as `Foreign`.
    #[tokio::test]
    async fn a_live_session_with_no_owner_is_foreign_not_unknown() {
        let manager = CappedSessionManager::new();
        let (id, _worker) = manager.create_session().await.unwrap();
        assert_eq!(manager.check_owner(&id, "jordan"), OwnerCheck::Foreign);
    }

    /// A close that is waiting for the transport must not have released the
    /// owner yet. The read guard here stands in for any in-flight request
    /// holding the session map, which is what the inner close waits behind.
    #[tokio::test]
    async fn a_session_mid_close_is_still_refused_to_another_subject() {
        let manager = Arc::new(CappedSessionManager::new());
        let (id, _worker) = manager.create_session().await.unwrap();
        manager.bind_owner(&id, "jordan");

        let in_flight = manager.inner.sessions.read().await;
        let closing = tokio::spawn({
            let manager = Arc::clone(&manager);
            let id = id.clone();
            async move { manager.close_session(&id).await }
        });
        tokio::time::sleep(Duration::from_millis(50)).await;
        assert!(
            !closing.is_finished(),
            "the close must be waiting on the map"
        );
        assert_eq!(manager.check_owner(&id, "casey"), OwnerCheck::Foreign);

        drop(in_flight);
        closing.await.unwrap().unwrap();
        assert_eq!(manager.check_owner(&id, "jordan"), OwnerCheck::Unknown);
        assert!(!manager.inner.has_session(&id).await.unwrap());
    }

    #[tokio::test]
    async fn an_unissued_or_closed_session_is_unknown() {
        let manager = CappedSessionManager::new();
        assert_eq!(
            manager.check_owner("never-issued", "jordan"),
            OwnerCheck::Unknown
        );
        let (id, _worker) = manager.create_session().await.unwrap();
        manager.bind_owner(&id, "jordan");
        manager.close_session(&id).await.unwrap();
        assert_eq!(manager.check_owner(&id, "jordan"), OwnerCheck::Unknown);
        manager.bind_owner(&id, "jordan");
        assert!(
            manager.live().is_empty(),
            "binding a session that is gone must record nothing"
        );
    }
}
