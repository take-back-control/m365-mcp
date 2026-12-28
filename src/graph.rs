//! Rustls-only Microsoft Graph client with bounded throttling retries.

use std::time::{Duration, SystemTime};

use reqwest::{Method, StatusCode, header};
use serde_json::Value;
use tokio::sync::{Semaphore, SemaphorePermit};

const GRAPH_BASE: &str = "https://graph.microsoft.com/v1.0";
const MAX_ATTEMPTS: u32 = 3;

/// The largest JSON answer to a read. Anyone can send a mail of 30 MB, and
/// four of those read at once needed more than 512 MB. An attachment of
/// [`crate::mcp::MAX_ATTACHMENT_BYTES`] in base64 fits.
const MAX_JSON_BYTES: u64 = 16 * 1024 * 1024;
/// An answer that outgrows this waits until no other large one is being read
/// and parsed.
const LARGE_ANSWER_BYTES: usize = 1024 * 1024;
static LARGE_ANSWER: Semaphore = Semaphore::const_new(1);
/// How long an answer may keep others waiting while nothing arrives.
const STALLED: Duration = Duration::from_secs(1);
/// The ceiling on a delay this client *chooses* — the exponential backoff
/// between attempts. It is not a ceiling on a delay Graph **asks** for; see
/// [`RETRY_BUDGET`].
const MAX_RETRY_DELAY: Duration = Duration::from_secs(8);

/// How long one call may spend asleep, across every attempt, before it gives up.
///
/// **`Retry-After` is honoured exactly or not at all.** Retrying earlier than
/// Graph asked is a hot retry against an overloaded service, and an MCP tool
/// call cannot sleep for minutes. Over the budget the call fails and the
/// refusal carries the delay Graph named, so the caller can decide to come
/// back.
///
/// **A refusal only names Graph when Graph named a delay.** Over the budget on a
/// response that carried no `Retry-After`, the wait would have been this
/// client's own [`exponential_backoff`], so the refusal says the budget is spent
/// and attributes no figure to the upstream.
const RETRY_BUDGET: Duration = Duration::from_secs(8);

/// An answer over [`MAX_JSON_BYTES`].
pub const TOO_LARGE: &str = "the answer is larger than 16 MB and was not read; ask for less at \
                             once, or open the item in Microsoft 365";

#[derive(Debug)]
pub struct GraphError {
    pub status: Option<StatusCode>,
    pub message: String,
    /// The `Retry-After` Graph sent, in whole seconds, when it sent one.
    ///
    /// Carried rather than only formatted into `message` so a caller can act on
    /// it. It is `None` for every failure that is not a throttled one.
    pub retry_after_secs: Option<u64>,
}

impl GraphError {
    pub fn is_auth_failure(&self) -> bool {
        self.status == Some(StatusCode::UNAUTHORIZED)
    }

    /// No connection was made, so nothing was sent.
    pub fn never_sent(&self) -> bool {
        self.status.is_none() && self.message.starts_with(UNREACHABLE)
    }

    pub fn is_forbidden(&self) -> bool {
        self.status == Some(StatusCode::FORBIDDEN)
    }

    pub fn is_transient(&self) -> bool {
        self.status.is_none_or(|status| {
            matches!(
                status,
                StatusCode::TOO_MANY_REQUESTS
                    | StatusCode::BAD_GATEWAY
                    | StatusCode::SERVICE_UNAVAILABLE
                    | StatusCode::GATEWAY_TIMEOUT
            )
        })
    }
}

impl std::fmt::Display for GraphError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self.status {
            Some(status) => write!(formatter, "Microsoft Graph {status}: {}", self.message),
            None => formatter.write_str(&self.message),
        }
    }
}

impl std::error::Error for GraphError {}

#[derive(Clone)]
pub struct GraphClient {
    http: reqwest::Client,
    /// Always `GRAPH_BASE` in a production build — `new` is the only
    /// constructor outside tests, and `graph_url` still refuses any absolute
    /// URL that is not Graph over https, which is what guards the follow-on
    /// links Graph itself hands back.
    base: String,
    /// Test-only: lets [`Self::download_preauthenticated`] reach a loopback
    /// stub. Always `false` from `new`, so production pins downloads to
    /// SharePoint over https.
    pub loopback_downloads: bool,
}

/// A media body Graph answered with, and the type it said it was.
pub struct Bytes {
    pub bytes: Vec<u8>,
    pub content_type: Option<String>,
}

/// The bytes of a file fetched from a pre-authenticated download URL.
pub struct Download {
    pub bytes: Vec<u8>,
}

/// How long a download may go without a byte arriving.
const DOWNLOAD_IDLE: Duration = Duration::from_secs(30);

/// A file being fetched from a pre-authenticated download URL, read piece by
/// piece and to at most the ceiling it was opened with.
pub struct DownloadStream {
    response: reqwest::Response,
    /// The length SharePoint declared. The body is then exactly this long, or
    /// reading it is an error.
    pub length: Option<u64>,
    received: u64,
    max_bytes: u64,
}

impl DownloadStream {
    /// Appends the next piece to `buffer`; false at the end of the file.
    pub async fn read_into(&mut self, buffer: &mut Vec<u8>) -> Result<bool, GraphError> {
        let refused = |message: String| GraphError {
            status: None,
            message,
            retry_after_secs: None,
        };
        let piece = tokio::time::timeout(DOWNLOAD_IDLE, self.response.chunk())
            .await
            .map_err(|_| refused("the download stalled".to_owned()))?
            .map_err(|error| refused(no_answer(&error)))?;
        let Some(piece) = piece else {
            return Ok(false);
        };
        self.received += u64::try_from(piece.len()).unwrap_or(u64::MAX);
        if self.received > self.max_bytes {
            return Err(refused(format!(
                "the file is larger than the {} byte ceiling; it was not downloaded",
                self.max_bytes
            )));
        }
        buffer.extend_from_slice(&piece);
        Ok(true)
    }
}

impl GraphClient {
    pub fn new() -> Self {
        let http = reqwest::Client::builder()
            .timeout(Duration::from_secs(30))
            .user_agent(concat!("m365-mcp/", env!("CARGO_PKG_VERSION")))
            // **Every request carries a bearer, so no redirect is followed.**
            // Pinning the host bounds where this client will *address* a
            // request; a 3xx is the upstream choosing a destination after the
            // token is already on the wire. Graph's JSON collections do not
            // redirect, so there is nothing to lose and the token cannot be
            // walked off-host by one.
            .redirect(reqwest::redirect::Policy::none())
            .build()
            .unwrap_or_default();
        Self {
            http,
            base: GRAPH_BASE.to_owned(),
            loopback_downloads: false,
        }
    }

    /// Points the client at a local stub so the retry, throttling and
    /// error-redaction paths can be exercised over real HTTP. Test-only: the
    /// production host pin must not be reachable from configuration.
    #[cfg(test)]
    pub fn with_base_url(base: impl Into<String>) -> Self {
        Self {
            http: reqwest::Client::builder()
                .timeout(Duration::from_secs(5))
                .redirect(reqwest::redirect::Policy::none())
                .build()
                .unwrap_or_default(),
            base: base.into(),
            loopback_downloads: true,
        }
    }

    pub async fn get(&self, token: &str, path: &str) -> Result<Value, GraphError> {
        self.request(token, Method::GET, path, None, false, MAX_ATTEMPTS)
            .await
    }

    pub async fn search(&self, token: &str, path: &str) -> Result<Value, GraphError> {
        self.request(token, Method::GET, path, None, true, MAX_ATTEMPTS)
            .await
    }

    /// A `GET` whose answer is bytes rather than JSON (a profile photo's
    /// `$value`), with the read retries and **at most `max_bytes`** read: a
    /// larger declared or delivered body is refused, never truncated.
    pub async fn get_bytes(
        &self,
        token: &str,
        path: &str,
        max_bytes: usize,
    ) -> Result<Bytes, GraphError> {
        let answer = self
            .exchange(
                token,
                &Exchange {
                    method: Method::GET,
                    path,
                    body: None,
                    consistency_eventual: false,
                    max_attempts: MAX_ATTEMPTS,
                    // A media download answers in its own type.
                    accept: "*/*",
                    max_bytes: Some(u64::try_from(max_bytes).unwrap_or(u64::MAX)),
                    raw: None,
                    headers: &[],
                },
            )
            .await?;
        match answer {
            Body::Whole {
                bytes,
                content_type,
                ..
            } => {
                refuse_web_page(content_type.as_deref())?;
                Ok(Bytes {
                    bytes,
                    content_type,
                })
            }
            Body::Oversize { .. } => Err(GraphError {
                status: None,
                message: format!(
                    "the response is larger than the {max_bytes} byte ceiling; it was not read"
                ),
                retry_after_secs: None,
            }),
        }
    }

    /// A `POST` to a Graph **action that reads and writes nothing**
    /// (`getMailTips`), retried like a `GET` because repeating it changes
    /// nothing. **Never a write**: a write goes through
    /// [`Self::write_once`], which is sent exactly once. Only
    /// `directory.rs`'s mail tips and `teams_digest.rs`'s `$batch`, whose
    /// sub-requests are all `GET`s, call this.
    pub async fn post_for_read(
        &self,
        token: &str,
        path: &str,
        body: Value,
    ) -> Result<Value, GraphError> {
        self.request(token, Method::POST, path, Some(body), false, MAX_ATTEMPTS)
            .await
    }

    /// One write, **sent exactly once**, whatever comes back.
    ///
    /// The read path retries a 429, a 5xx and a transport failure, which is
    /// harmless for a `GET` and is a duplicate for a write: a `send` that timed
    /// out after Graph accepted it, retried, is the same mail sent twice, and a
    /// meeting created twice invites everybody twice. A transport failure or a
    /// 5xx leaves the outcome **unknown**, and only the caller can find out
    /// which it was, by looking. A 429 was refused before it was acted on, so
    /// the delay Graph named still reaches the caller through
    /// `retry_after_secs`; this client simply does not act on it itself.
    ///
    /// Only the write tools call this: The delegate ones, with
    /// `/users/{principal}/...` or `/chats/{id}/...` paths built by
    /// `delegate.rs`, and `create_online_meeting`, with `/me/onlineMeetings`
    /// from `meetings_write.rs`. `graph_url` refuses any absolute URL that is
    /// not Graph.
    pub async fn write_once(
        &self,
        token: &str,
        method: Method,
        path: &str,
        body: Option<Value>,
    ) -> Result<Value, GraphError> {
        self.request(token, method, path, body, false, 1).await
    }

    /// [`Self::write_once`] with extra headers (`If-Match` for Planner,
    /// `workbook-session-id` for Excel) and, with `raw`, a body that is not
    /// JSON (a file upload, a `OneNote` page's HTML). **Sent exactly once.**
    pub async fn write_once_with(
        &self,
        token: &str,
        method: Method,
        path: &str,
        body: Option<Value>,
        raw: Option<&RawBody>,
        headers: &[(&str, String)],
    ) -> Result<Value, GraphError> {
        self.json_exchange(
            token,
            Exchange {
                method,
                path,
                body,
                consistency_eventual: false,
                max_attempts: 1,
                accept: "application/json",
                max_bytes: None,
                raw,
                headers,
            },
        )
        .await
    }

    /// A `GET` with extra headers (`Prefer`, a workbook session), retried
    /// like [`Self::get`].
    pub async fn get_with(
        &self,
        token: &str,
        path: &str,
        headers: &[(&str, String)],
    ) -> Result<Value, GraphError> {
        self.json_exchange(
            token,
            Exchange {
                method: Method::GET,
                path,
                body: None,
                consistency_eventual: false,
                max_attempts: MAX_ATTEMPTS,
                accept: "application/json",
                max_bytes: None,
                raw: None,
                headers,
            },
        )
        .await
    }

    /// A `GET` whose answer is not JSON (a meeting transcript's `text/vtt`),
    /// with the same retries as [`Self::get`], asking for `accept`, and read
    /// to at most `max_bytes`. A body over the ceiling is not an error from
    /// Graph, so it comes back as [`TextBody::Oversize`] for the caller to
    /// refuse in its own words.
    pub async fn get_text(
        &self,
        token: &str,
        path: &str,
        accept: &str,
        max_bytes: u64,
    ) -> Result<TextBody, GraphError> {
        let answer = self
            .exchange(
                token,
                &Exchange {
                    method: Method::GET,
                    path,
                    body: None,
                    consistency_eventual: false,
                    max_attempts: MAX_ATTEMPTS,
                    accept,
                    max_bytes: Some(max_bytes),
                    raw: None,
                    headers: &[],
                },
            )
            .await?;
        Ok(match answer {
            Body::Whole {
                bytes,
                content_type,
                ..
            } => {
                if !accept.contains("html") {
                    refuse_web_page(content_type.as_deref())?;
                }
                TextBody::Text {
                    text: String::from_utf8_lossy(&bytes).into_owned(),
                }
            }
            Body::Oversize { bytes } => TextBody::Oversize { bytes },
        })
    }

    async fn request(
        &self,
        token: &str,
        method: Method,
        path: &str,
        body: Option<Value>,
        consistency_eventual: bool,
        max_attempts: u32,
    ) -> Result<Value, GraphError> {
        self.json_exchange(
            token,
            Exchange {
                method,
                path,
                body,
                consistency_eventual,
                max_attempts,
                accept: "application/json",
                max_bytes: None,
                raw: None,
                headers: &[],
            },
        )
        .await
    }

    /// One exchange whose answer is JSON, or nothing.
    ///
    /// Only a read has a ceiling: a write whose answer is too large has
    /// happened all the same.
    #[expect(
        clippy::significant_drop_in_scrutinee,
        reason = "a large answer keeps its slot until it is parsed"
    )]
    async fn json_exchange(
        &self,
        token: &str,
        mut call: Exchange<'_>,
    ) -> Result<Value, GraphError> {
        if call.max_attempts > 1 {
            call.max_bytes = Some(MAX_JSON_BYTES);
        }
        let (bytes, status, content_type, slot) = match self.exchange(token, &call).await? {
            Body::Whole {
                bytes,
                status,
                content_type,
                slot,
            } => (bytes, status, content_type, slot),
            Body::Oversize { .. } => {
                return Err(GraphError {
                    status: None,
                    message: TOO_LARGE.to_owned(),
                    retry_after_secs: None,
                });
            }
        };
        if bytes.is_empty() {
            return Ok(Value::Null);
        }
        refuse_web_page(content_type.as_deref())?;
        let parsed = serde_json::from_slice(&bytes);
        drop(bytes);
        drop(slot);
        parsed.map_err(|error| GraphError {
            status: Some(status),
            message: format!("invalid JSON response: {error}"),
            retry_after_secs: None,
        })
    }

    /// **The one retry loop**, for every read: JSON ([`Self::request`], and
    /// so [`Self::get`], [`Self::search`] and [`Self::post_for_read`]), text
    /// ([`Self::get_text`]) and bytes ([`Self::get_bytes`]).
    /// [`Self::write_once`] comes through here too, with one attempt, which
    /// is what keeps a write from ever being repeated.
    async fn exchange(&self, token: &str, call: &Exchange<'_>) -> Result<Body, GraphError> {
        let max_attempts = call.max_attempts;
        let max_bytes = call.max_bytes.unwrap_or(u64::MAX);
        let url = self.graph_url(call.path)?;
        let mut last_error = None;
        // Every sleep this call makes, so the bound is on the whole call rather
        // than on each wait: three attempts each sleeping the maximum is not a
        // bounded call.
        let mut slept = Duration::ZERO;
        for attempt in 1..=max_attempts {
            // A body that breaks off is the same failure as a request that
            // got no answer.
            let answered = match self.build(token, &url, call).send().await {
                Ok(response) if response.status().is_success() => {
                    match read_capped(response, max_bytes).await {
                        Ok(body) => return Ok(body),
                        Err(error) => Err(error),
                    }
                }
                Ok(response) => Ok(response),
                Err(error) => Err(GraphError {
                    status: None,
                    message: no_answer(&error),
                    retry_after_secs: None,
                }),
            };
            let response = match answered {
                Ok(response) => response,
                Err(graph_error) => {
                    // Three waits of 30 seconds outlast most MCP clients.
                    if attempt == max_attempts || graph_error.message == TIMED_OUT {
                        return Err(graph_error);
                    }
                    let wait = exponential_backoff(attempt);
                    if slept.saturating_add(wait) > RETRY_BUDGET {
                        return Err(graph_error);
                    }
                    last_error = Some(graph_error);
                    slept = slept.saturating_add(wait);
                    tokio::time::sleep(wait).await;
                    continue;
                }
            };
            let status = response.status();
            let retry_after = response
                .headers()
                .get(header::RETRY_AFTER)
                .and_then(|value| value.to_str().ok())
                .and_then(parse_retry_after);
            let text = response.text().await.unwrap_or_default();
            let graph_error = GraphError {
                status: Some(status),
                message: safe_graph_message(&text),
                retry_after_secs: retry_after.map(whole_seconds_rounded_up),
            };
            if !graph_error.is_transient() || attempt == max_attempts {
                return Err(graph_error);
            }
            // **Honour the delay or refuse; never shorten it.** `retry_after`
            // is what Graph asked for and is used unmodified. Only the decision
            // to wait at all is ours.
            // **Saturating, not `+`.** `Retry-After` is whatever the response
            // carried, unclamped, so a header reading `18446744073709551615`
            // produces a `Duration` that overflows any non-zero `slept`.
            // `Duration`'s `Add` panics on overflow, which would turn a hostile or broken header into a
            // downed tool call rather than a refusal.
            let wait = retry_after.unwrap_or_else(|| exponential_backoff(attempt));
            if slept.saturating_add(wait) > RETRY_BUDGET {
                // **Only a delay Graph actually named may be attributed to
                // Graph.** Without a `Retry-After` the wait is
                // `exponential_backoff`, chosen here, so the message names
                // this server's budget and `retry_after_secs` stays `None`.
                let message = match retry_after {
                    Some(asked) => format!(
                        "{}; Microsoft Graph asked for a {}-second wait, over this server's \
                         {}-second retry budget, so the request was not retried",
                        graph_error.message,
                        whole_seconds_rounded_up(asked),
                        RETRY_BUDGET.as_secs()
                    ),
                    None => format!(
                        "{}; this server's {}-second retry budget is spent, so the request was \
                         not retried. Microsoft Graph named no delay on this response",
                        graph_error.message,
                        RETRY_BUDGET.as_secs()
                    ),
                };
                return Err(GraphError {
                    message,
                    ..graph_error
                });
            }
            last_error = Some(graph_error);
            slept = slept.saturating_add(wait);
            tokio::time::sleep(wait).await;
        }
        Err(last_error.unwrap_or_else(|| GraphError {
            status: None,
            message: "request failed".to_owned(),
            retry_after_secs: None,
        }))
    }
}

impl GraphClient {
    /// Fetch a file from the `@microsoft.graph.downloadUrl` Graph returned for
    /// a drive item, **without a bearer**, and refuse more than `max_bytes`.
    ///
    /// The URL is pre-authenticated: SharePoint put a short-lived credential in
    /// its query, so sending the Graph bearer as well would hand a token for
    /// the whole account to a host that does not need it. The host is pinned to
    /// `*.sharepoint.com` over https on a dot boundary, so a value that did not
    /// come from SharePoint is refused before any request, and redirects are
    /// not followed (the client's policy), so it cannot be walked elsewhere.
    ///
    /// The ceiling is enforced twice: on a declared `Content-Length` before the
    /// body is read, and on the bytes actually received, because a length can
    /// be absent or wrong.
    pub async fn download_preauthenticated(
        &self,
        url: &str,
        max_bytes: u64,
    ) -> Result<Download, GraphError> {
        let mut stream = self.open_download(url, max_bytes, None).await?;
        let mut bytes = Vec::new();
        while stream.read_into(&mut bytes).await? {}
        Ok(Download { bytes })
    }

    /// [`Self::download_preauthenticated`] without reading the body: the
    /// caller takes it from the stream. `timeout` replaces the client's for
    /// the whole download, for a file too large for the usual one.
    pub async fn open_download(
        &self,
        url: &str,
        max_bytes: u64,
        timeout: Option<Duration>,
    ) -> Result<DownloadStream, GraphError> {
        let refused = |message: String| GraphError {
            status: None,
            message,
            retry_after_secs: None,
        };
        if !download_allowed(url, self.loopback_downloads) {
            return Err(refused(
                "refused a download URL that is not https on a SharePoint host".to_owned(),
            ));
        }
        let mut request = self.http.get(url);
        if let Some(timeout) = timeout {
            request = request.timeout(timeout);
        }
        let response = request
            .send()
            .await
            .map_err(|error| refused(no_answer(&error)))?;
        let status = response.status();
        if !status.is_success() {
            // **Not retried here**: a download is one request on a link that
            // expires, and the caller fetches a fresh link on the next call.
            // The delay SharePoint named is carried so the refusal can say
            // when to come back.
            let retry_after = response
                .headers()
                .get(header::RETRY_AFTER)
                .and_then(|value| value.to_str().ok())
                .and_then(parse_retry_after);
            let text = response.text().await.unwrap_or_default();
            return Err(GraphError {
                status: Some(status),
                message: safe_graph_message(&text),
                retry_after_secs: retry_after.map(whole_seconds_rounded_up),
            });
        }
        let length = response.content_length();
        if length.is_some_and(|length| length > max_bytes) {
            return Err(refused(format!(
                "the file is larger than the {max_bytes} byte ceiling; it was not downloaded"
            )));
        }
        Ok(DownloadStream {
            response,
            length,
            received: 0,
            max_bytes,
        })
    }

    pub fn graph_url(&self, path: &str) -> Result<String, GraphError> {
        absolute_or_relative(path, &self.base)
    }
}

impl GraphClient {
    /// One attempt's request.
    fn build(&self, token: &str, url: &str, call: &Exchange<'_>) -> reqwest::RequestBuilder {
        let mut request = self
            .http
            .request(call.method.clone(), url)
            .bearer_auth(token)
            .header(header::ACCEPT, call.accept);
        if call.consistency_eventual {
            request = request.header("ConsistencyLevel", "eventual");
        }
        let immutable = wants_immutable_ids(call.path);
        let mut preferred = false;
        for (name, value) in call.headers {
            if immutable && name.eq_ignore_ascii_case("prefer") {
                preferred = true;
                request = request.header(*name, format!("{value}, {IMMUTABLE_ID_PREFERENCE}"));
            } else {
                request = request.header(*name, value);
            }
        }
        if immutable && !preferred {
            request = request.header("Prefer", IMMUTABLE_ID_PREFERENCE);
        }
        if let Some(raw) = call.raw {
            request = request
                .header(header::CONTENT_TYPE, &raw.content_type)
                .body(raw.bytes.clone());
        } else if let Some(value) = &call.body {
            request = request.json(value);
        } else if call.method != Method::GET {
            // Graph answers a body-less `POST .../send` without a length
            // with 411 Length Required, so an empty write says it is empty.
            request = request.header(header::CONTENT_LENGTH, "0");
        }
        request
    }
}

/// The preference that makes Graph answer with immutable Outlook ids.
pub const IMMUTABLE_ID_PREFERENCE: &str = "IdType=\"ImmutableId\"";

/// **Every Outlook mail request asks for immutable ids.** A regular message
/// id changes when the message moves to another folder (a draft archived,
/// a mail filed), so an id a tool handed out stopped working; an immutable
/// one stays while the item stays in the mailbox. The preference applies per
/// request, so it goes on every one, reads and writes alike. Teams messages
/// (`/chats/…/messages`, `/teams/…/messages`) are not Outlook items and are
/// left alone. It does not survive a delete-and-recreate, which is what a
/// desktop client's save is: see `draft_ledger`.
pub fn wants_immutable_ids(path: &str) -> bool {
    let path = path.split('?').next().unwrap_or_default();
    if path.contains("/chats/") || path.contains("/teams/") || path.contains("/channels/") {
        return false;
    }
    path.contains("/messages") || path.contains("/mailFolders") || path.ends_with("/sendMail")
}

/// One request the retry loop sends.
struct Exchange<'a> {
    method: Method,
    path: &'a str,
    body: Option<Value>,
    consistency_eventual: bool,
    max_attempts: u32,
    accept: &'a str,
    /// `None` reads the whole body; a JSON read gets [`MAX_JSON_BYTES`].
    max_bytes: Option<u64>,
    /// A body that is not JSON (an upload, a `OneNote` page), sent instead
    /// of `body` when present.
    raw: Option<&'a RawBody>,
    /// Extra request headers (`If-Match`, `Prefer`, a workbook session).
    headers: &'a [(&'a str, String)],
}

/// A request body that is not JSON, and the type it is.
#[derive(Debug, Clone)]
pub struct RawBody {
    pub content_type: String,
    pub bytes: Vec<u8>,
}

/// A successful answer's body as the retry loop read it.
enum Body {
    /// Everything Graph sent, and the type it said it was.
    Whole {
        status: StatusCode,
        content_type: Option<String>,
        bytes: Vec<u8>,
        /// Held by a large answer until it is dealt with.
        slot: Option<SemaphorePermit<'static>>,
    },
    /// Larger than the ceiling the caller set: `bytes` is the declared
    /// length, or what had arrived when the ceiling was passed. Nothing past
    /// the ceiling was read.
    Oversize { bytes: u64 },
}

/// The `Content-Type` a response declared, if it was readable.
fn content_type(response: &reqwest::Response) -> Option<String> {
    response
        .headers()
        .get(header::CONTENT_TYPE)
        .and_then(|value| value.to_str().ok())
        .map(str::to_owned)
}

/// A successful text answer's body.
pub enum TextBody {
    /// The whole body, decoded as UTF-8 (invalid sequences replaced).
    Text { text: String },
    /// Larger than the ceiling the caller set: `bytes` is the declared
    /// length, or what had arrived when the ceiling was passed. Nothing past
    /// the ceiling was read.
    Oversize { bytes: u64 },
}

/// A web page where data was asked for comes from a proxy, not from Graph.
fn refuse_web_page(content_type: Option<&str>) -> Result<(), GraphError> {
    if content_type.is_none_or(|kind| !kind.to_ascii_lowercase().starts_with("text/html")) {
        return Ok(());
    }
    Err(GraphError {
        status: None,
        message: "Microsoft 365 answered with a web page instead of data; a proxy may be in the \
                  way, or the service is in maintenance"
            .to_owned(),
        retry_after_secs: None,
    })
}

const UNREACHABLE: &str = "Microsoft 365 cannot be reached";
pub const TIMED_OUT: &str = "Microsoft 365 did not answer in time";
pub const BROKE_OFF: &str = "the connection to Microsoft 365 broke off";

/// Why there was no complete answer. **Never the URL**, which reqwest's
/// `Display` appends: a download link carries SharePoint's `tempauth`
/// credential in its query, and a Graph path names people.
fn no_answer(error: &reqwest::Error) -> String {
    if error.is_connect() {
        let mut cause = std::error::Error::source(error);
        while let Some(inner) = cause.and_then(std::error::Error::source) {
            cause = Some(inner);
        }
        let cause = match cause.map(ToString::to_string) {
            // The text of a certificate error lists host names.
            Some(text) if text.contains("certificate") => " (its certificate is not valid)".into(),
            Some(text) => format!(" ({text})"),
            None => String::new(),
        };
        format!("{UNREACHABLE}{cause}; try again in a few minutes")
    } else if error.is_timeout() {
        TIMED_OUT.to_owned()
    } else {
        BROKE_OFF.to_owned()
    }
}

/// The body of a successful response, refusing more than `ceiling` bytes on
/// the declared length before reading and on the bytes actually received. A
/// large one waits for [`LARGE_ANSWER`]; while nothing arrives, others may go.
async fn read_capped(mut response: reqwest::Response, ceiling: u64) -> Result<Body, GraphError> {
    let status = response.status();
    let content_type = content_type(&response);
    if let Some(length) = response.content_length().filter(|length| *length > ceiling) {
        return Ok(Body::Oversize { bytes: length });
    }
    let mut bytes = Vec::new();
    let mut slot = None;
    loop {
        let chunk = if let Ok(chunk) = tokio::time::timeout(STALLED, response.chunk()).await {
            chunk
        } else {
            slot = None;
            response.chunk().await
        };
        let chunk = chunk.map_err(|error| GraphError {
            status: None,
            message: no_answer(&error),
            retry_after_secs: None,
        })?;
        let length = bytes.len() + chunk.as_ref().map_or(0, axum::body::Bytes::len);
        let received = u64::try_from(length).unwrap_or(u64::MAX);
        if received > ceiling {
            return Ok(Body::Oversize { bytes: received });
        }
        // Also at the end: the answer is read as JSON under the slot.
        if slot.is_none() && length > LARGE_ANSWER_BYTES {
            // Fails only once the semaphore is closed, which nobody does.
            slot = LARGE_ANSWER.acquire().await.ok();
        }
        let Some(chunk) = chunk else {
            break;
        };
        bytes.extend_from_slice(&chunk);
    }
    Ok(Body::Whole {
        status,
        content_type,
        bytes,
        slot,
    })
}

/// Refuses a `.` or `..` path segment: the URL parser resolves it even when
/// percent-encoded, so an id of `..` would address the parent resource.
fn absolute_or_relative(path: &str, base: &str) -> Result<String, GraphError> {
    let segments = path.split('?').next().unwrap_or_default();
    if segments.split('/').any(|segment| {
        matches!(
            segment.to_ascii_lowercase().replace("%2e", ".").as_str(),
            "." | ".."
        )
    }) {
        return Err(GraphError {
            status: Some(StatusCode::BAD_REQUEST),
            message: "refused a path with a `.` or `..` segment; check the id".to_owned(),
            retry_after_secs: None,
        });
    }
    if path.starts_with("http://") || path.starts_with("https://") {
        let parsed = url::Url::parse(path).map_err(|_| GraphError {
            status: None,
            message: "invalid Graph URL".to_owned(),
            retry_after_secs: None,
        })?;
        if parsed.scheme() != "https" || parsed.host_str() != Some("graph.microsoft.com") {
            return Err(GraphError {
                status: None,
                message: "refused non-Graph URL".to_owned(),
                retry_after_secs: None,
            });
        }
        return Ok(path.to_owned());
    }
    Ok(format!("{base}/{}", path.trim_start_matches('/')))
}

/// `https` on `<something>.sharepoint.com`, port 443, no userinfo.
///
/// The bare `sharepoint.com` is refused: a download URL always names a
/// tenant's own host. The dot boundary refuses `evilsharepoint.com`.
pub fn is_sharepoint_download_url(raw: &str) -> bool {
    let Ok(url) = url::Url::parse(raw) else {
        return false;
    };
    let Some(host) = url.host_str() else {
        return false;
    };
    let host = host.to_ascii_lowercase();
    url.scheme() == "https"
        && url.username().is_empty()
        && url.password().is_none()
        && url.port().is_none_or(|port| port == 443)
        && host
            .strip_suffix(".sharepoint.com")
            .is_some_and(|tenant| !tenant.is_empty())
}

/// The decision the download path makes, as one pure function so a test can
/// hold the production answer (`loopback = false`) rather than only the helper.
pub fn download_allowed(url: &str, loopback: bool) -> bool {
    is_sharepoint_download_url(url) || loopback && is_loopback_url(url)
}

fn is_loopback_url(raw: &str) -> bool {
    url::Url::parse(raw).is_ok_and(|url| url.host_str() == Some("127.0.0.1"))
}

/// What Graph asked for, unclamped: the caller decides whether to wait or
/// refuse.
fn parse_retry_after(raw: &str) -> Option<Duration> {
    if let Ok(seconds) = raw.parse::<u64>() {
        return Some(Duration::from_secs(seconds));
    }
    let at = httpdate::parse_http_date(raw).ok()?;
    // A date already in the past means "now", not a negative wait.
    Some(at.duration_since(SystemTime::now()).unwrap_or_default())
}

/// The delay as whole seconds, **rounded up**.
///
/// `Duration::as_secs` truncates, so an `Retry-After` HTTP-date 29.5 seconds
/// out would be reported as 29 and a client that waits that long comes back
/// *before* Graph said it could. Rounding up can only ever ask a caller to wait
/// slightly longer than necessary, which is the harmless direction.
fn whole_seconds_rounded_up(delay: Duration) -> u64 {
    delay
        .as_secs()
        .saturating_add(u64::from(delay.subsec_nanos() > 0))
}

fn exponential_backoff(attempt: u32) -> Duration {
    Duration::from_millis(u64::from(2_u32.pow(attempt)) * 250).min(MAX_RETRY_DELAY)
}

/// The error code of Exchange for an id it cannot read, such as a folder name.
pub const MALFORMED_ID: &str = "ErrorInvalidIdMalformed";

pub fn safe_graph_message(raw: &str) -> String {
    let parsed = serde_json::from_str::<Value>(raw).ok();
    let text = |pointer: &str| parsed.as_ref()?.pointer(pointer)?.as_str();
    let message = text("/error/message").unwrap_or("upstream request rejected");
    // Told apart from other refusals by its code only.
    let code = text("/error/code").filter(|code| *code == MALFORMED_ID);
    let named = code.map_or_else(|| message.to_owned(), |code| format!("{code}: {message}"));
    named.chars().take(400).collect()
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {
    use std::sync::Arc;
    use std::sync::atomic::{AtomicUsize, Ordering};

    use super::*;

    #[tokio::test]
    async fn a_read_that_timed_out_is_not_repeated() {
        // Connections are made by the system; nobody ever answers them.
        let listener = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
        listener.set_nonblocking(true).unwrap();
        let base = format!("http://{}", listener.local_addr().unwrap());
        let graph = GraphClient {
            http: reqwest::Client::builder()
                .timeout(Duration::from_millis(100))
                .build()
                .unwrap(),
            ..GraphClient::with_base_url(base)
        };
        let error = graph.get("t", "/me").await.unwrap_err();
        assert_eq!(error.message, TIMED_OUT);
        assert!(listener.accept().is_ok());
        assert!(listener.accept().is_err(), "asked again");
        let shown = crate::mcp::map_graph_error(&error).message;
        assert!(shown.ends_with("; try again in a few minutes"), "{shown}");
    }

    #[tokio::test]
    async fn a_missing_answer_names_the_cause_and_never_the_address() {
        let listener = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
        let address = listener.local_addr().unwrap();
        let get = || {
            reqwest::Client::builder()
                .timeout(Duration::from_millis(50))
                .build()
                .unwrap()
                .get(format!("http://{address}/x?tempauth=secret"))
                .send()
        };
        let slow = no_answer(&get().await.unwrap_err());
        assert!(slow.contains("in time"), "{slow}");
        drop(listener);
        let refused = no_answer(&get().await.unwrap_err());
        assert!(refused.contains("cannot be reached ("), "{refused}");
        let error = |message| GraphError {
            status: None,
            message,
            retry_after_secs: None,
        };
        assert!(error(refused.clone()).never_sent());
        assert!(!error(slow.clone()).never_sent());
        assert!(!format!("{slow}{refused}").contains("secret"));
    }

    #[test]
    fn graph_url_refuses_other_hosts() {
        let client = GraphClient::new();
        assert!(
            client
                .graph_url("https://graph.microsoft.com/v1.0/me")
                .is_ok()
        );
        assert!(client.graph_url("https://attacker.example/token").is_err());
        // The absolute-URL guard is independent of the base, so a test client
        // still cannot be talked into following a link off-host.
        let stub = GraphClient::with_base_url("http://127.0.0.1:1/v1.0");
        assert!(stub.graph_url("https://attacker.example/token").is_err());
        assert!(stub.graph_url("http://insecure.example/x").is_err());
    }

    /// The parser returns the number Graph sent; the call site does the
    /// bounding, which
    /// `a_retry_after_over_the_budget_is_refused_rather_than_retried_early`
    /// holds.
    #[test]
    fn retry_after_is_reported_as_sent_rather_than_shortened() {
        assert_eq!(parse_retry_after("999"), Some(Duration::from_secs(999)));
        assert_eq!(parse_retry_after("1"), Some(Duration::from_secs(1)));
        assert_eq!(parse_retry_after("not a delay"), None);
        // An HTTP-date already past is "now", never a wait that underflows.
        assert_eq!(
            parse_retry_after("Wed, 21 Oct 2015 07:28:00 GMT"),
            Some(Duration::ZERO)
        );
    }

    #[test]
    fn upstream_error_bodies_are_reduced_to_their_message() {
        // Graph error payloads can carry request ids, client ids and inner
        // exception detail. Only the human message may reach the client.
        let raw = r#"{"error":{"code":"ErrorAccessDenied","message":"Access is denied.",
            "innerError":{"request-id":"9f2c","client-request-id":"51a8","date":"2026-08-22"}}}"#;
        let reduced = safe_graph_message(raw);
        assert_eq!(reduced, "Access is denied.");
        assert!(
            !reduced.contains("9f2c"),
            "leaked an inner error: {reduced}"
        );

        assert_eq!(
            safe_graph_message(
                r#"{"error":{"code":"ErrorInvalidIdMalformed","message":"Id is malformed."}}"#
            ),
            format!("{MALFORMED_ID}: Id is malformed.")
        );
        assert_eq!(
            safe_graph_message("<html>gateway</html>"),
            "upstream request rejected"
        );
        assert!(
            safe_graph_message(&format!(
                r#"{{"error":{{"message":"{}"}}}}"#,
                "x".repeat(900)
            ))
            .len()
                <= 400
        );
    }

    /// A stub that answers a fixed script of statuses, so the retry loop can be
    /// driven over real HTTP rather than asserted from reading it.
    async fn stub(script: Vec<(u16, &'static str)>) -> (String, Arc<AtomicUsize>) {
        use axum::Router;

        let calls = Arc::new(AtomicUsize::new(0));
        let seen = calls.clone();
        let script = Arc::new(script);
        // A fallback matches any method and path, so the stub does not depend
        // on axum's path-pattern syntax.
        let app = Router::new().fallback({
            move || {
                let script = script.clone();
                let seen = seen.clone();
                async move {
                    let index = seen.fetch_add(1, Ordering::SeqCst).min(script.len() - 1);
                    let (status, body) = script[index];
                    (
                        axum::http::StatusCode::from_u16(status)
                            .unwrap_or(axum::http::StatusCode::INTERNAL_SERVER_ERROR),
                        body,
                    )
                }
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });
        (format!("http://{addr}/v1.0"), calls)
    }

    /// A write whose answer is too large has happened, so it must not read as
    /// a failure.
    #[tokio::test]
    async fn an_oversized_answer_is_refused_for_a_read_only() {
        let body = serde_json::json!({ "text": "x".repeat(17 * 1024 * 1024) }).to_string();
        let app = axum::Router::new().fallback(move || std::future::ready(body.clone()));
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let base = format!("http://{}/v1.0", listener.local_addr().unwrap());
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });
        let client = GraphClient::with_base_url(base);
        let error = client.get("t", "/me").await.unwrap_err();
        assert!(error.message.contains("larger than 16 MB"), "{error:?}");
        let write = client.write_once("t", Method::POST, "/me", None);
        assert!(write.await.unwrap()["text"].is_string());
    }

    #[tokio::test]
    async fn a_throttled_request_is_retried_and_can_still_succeed() {
        let (base, calls) = stub(vec![
            (429, r#"{"error":{"message":"too many requests"}}"#),
            (200, r#"{"displayName":"Jordan Example"}"#),
        ])
        .await;
        let value = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap();
        assert_eq!(value["displayName"], "Jordan Example");
        assert_eq!(calls.load(Ordering::SeqCst), 2, "429 was not retried");
    }

    #[tokio::test]
    async fn a_permission_error_is_returned_immediately_not_retried() {
        // Retrying a 403 cannot help and multiplies the load on Graph while a
        // consent problem is being diagnosed.
        let (base, calls) = stub(vec![(
            403,
            r#"{"error":{"code":"ErrorAccessDenied","message":"Access is denied."}}"#,
        )])
        .await;
        let error = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap_err();
        assert!(error.is_forbidden());
        assert_eq!(error.message, "Access is denied.");
        assert_eq!(calls.load(Ordering::SeqCst), 1, "403 should not be retried");
    }

    #[tokio::test]
    async fn a_persistently_failing_upstream_gives_up_after_max_attempts() {
        let (base, calls) = stub(vec![(503, r#"{"error":{"message":"unavailable"}}"#)]).await;
        let error = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap_err();
        assert!(error.is_transient());
        assert_eq!(
            calls.load(Ordering::SeqCst),
            MAX_ATTEMPTS as usize,
            "retry budget not honoured"
        );
    }

    /// A stub that answers 429 with an explicit `Retry-After`, so the wait the
    /// server asked for can be driven over real HTTP rather than asserted from
    /// reading the parser.
    async fn throttling_stub(
        retry_after: &'static str,
        then: (u16, &'static str),
    ) -> (String, Arc<AtomicUsize>) {
        use axum::Router;
        use axum::response::IntoResponse;

        let calls = Arc::new(AtomicUsize::new(0));
        let seen = calls.clone();
        let app = Router::new().fallback({
            move || {
                let seen = seen.clone();
                async move {
                    let index = seen.fetch_add(1, Ordering::SeqCst);
                    if index == 0 {
                        return (
                            axum::http::StatusCode::TOO_MANY_REQUESTS,
                            [(axum::http::header::RETRY_AFTER, retry_after)],
                            r#"{"error":{"message":"too many requests"}}"#,
                        )
                            .into_response();
                    }
                    (
                        axum::http::StatusCode::from_u16(then.0)
                            .unwrap_or(axum::http::StatusCode::INTERNAL_SERVER_ERROR),
                        then.1,
                    )
                        .into_response()
                }
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });
        (format!("http://{addr}/v1.0"), calls)
    }

    /// **Clamping `Retry-After` retries earlier than Graph asked for.**
    ///
    /// Asserts the call site rather than the parser: it counts the requests
    /// the stub received, which is what distinguishes "waited less than asked
    /// and retried" from "did not retry".
    #[tokio::test]
    async fn a_retry_after_over_the_budget_is_refused_rather_than_retried_early() {
        let (base, calls) = throttling_stub("9", (200, r#"{"ok":true}"#)).await;
        let result = GraphClient::with_base_url(base).get("t", "/me").await;
        assert_eq!(
            calls.load(Ordering::SeqCst),
            1,
            "a delay over the budget must not be retried at all"
        );
        let error = result.unwrap_err();
        assert!(
            error.message.contains('9'),
            "the refusal must carry the delay Graph asked for; got: {}",
            error.message
        );
    }

    /// The control, without which the test above is satisfied by a client that
    /// never retries a 429 at all.
    ///
    /// A delay inside the budget is slept for **in full** and the call is then
    /// re-sent. The elapsed assertion is what separates *honoured* from
    /// *accepted*: shortening one second to nothing would leave the call count
    /// right and the behaviour wrong.
    #[tokio::test]
    async fn a_retry_after_inside_the_budget_is_waited_out_in_full_and_then_retried() {
        let (base, calls) =
            throttling_stub("1", (200, r#"{"displayName":"Jordan Example"}"#)).await;
        let started = std::time::Instant::now();
        let value = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap();
        let elapsed = started.elapsed();
        assert_eq!(value["displayName"], "Jordan Example");
        assert_eq!(calls.load(Ordering::SeqCst), 2, "the 429 was not retried");
        assert!(
            elapsed >= Duration::from_secs(1),
            "the retry came back early: {elapsed:?}"
        );
    }

    /// The delay survives onto the error a caller reads, rather than only into
    /// the sentence. `map_graph_error` puts it in front of the model.
    #[tokio::test]
    async fn a_refused_throttle_carries_the_delay_as_a_number_too() {
        let (base, _) = throttling_stub("120", (200, "{}")).await;
        let error = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap_err();
        assert_eq!(error.retry_after_secs, Some(120));
        assert!(error.is_transient());
    }

    #[test]
    fn a_reported_delay_rounds_up_because_rounding_down_invites_an_early_retry() {
        assert_eq!(whole_seconds_rounded_up(Duration::ZERO), 0);
        assert_eq!(whole_seconds_rounded_up(Duration::from_nanos(1)), 1);
        assert_eq!(whole_seconds_rounded_up(Duration::from_millis(1500)), 2);
        assert_eq!(whole_seconds_rounded_up(Duration::from_secs(9)), 9);
        assert_eq!(
            whole_seconds_rounded_up(Duration::from_secs(u64::MAX)),
            u64::MAX,
            "the rounding must saturate rather than wrap to zero"
        );
    }

    /// **A `Retry-After` HTTP-date is a deadline, and the number this server
    /// reports has to reach it.**
    ///
    /// The oracle is the deadline **as it was serialised into the header**,
    /// parsed back out, because that is the only deadline the client can have
    /// seen: `fmt_http_date` writes whole seconds, so the wire value is the
    /// pre-serialisation `deadline` truncated down by up to a second.
    /// Asserting against `deadline` itself would ask the client to reach a
    /// moment it was never told about; the fixed-clock test below is that case.
    ///
    /// Against the header deadline the assertion holds for any elapsed time,
    /// not just a fast machine: the reported figure is that deadline minus the
    /// moment the client parsed it, rounded **up**, and the assertion runs no
    /// earlier than that parse. Truncating the fractional second instead of
    /// rounding up breaks it.
    #[tokio::test]
    async fn an_http_date_delay_is_reported_as_a_wait_that_actually_reaches_it() {
        let header: &'static str = Box::leak(
            httpdate::fmt_http_date(SystemTime::now() + Duration::from_secs(30)).into_boxed_str(),
        );
        // The deadline the client is actually handed, recovered from the
        // header rather than from the value that was serialised into it.
        let deadline = httpdate::parse_http_date(header).unwrap();
        let (base, _) = throttling_stub(header, (200, "{}")).await;
        let error = GraphClient::with_base_url(base)
            .get("t", "/me")
            .await
            .unwrap_err();
        let reported = error.retry_after_secs.unwrap();
        assert!(
            SystemTime::now() + Duration::from_secs(reported) >= deadline,
            "waiting the reported {reported}s comes back before Graph's deadline"
        );
    }

    /// **Why the test above compares against the header and not against the
    /// deadline that was serialised into it**, on a fixed clock rather than by
    /// waiting for the flake.
    ///
    /// The whole computation is `SystemTime` arithmetic, so it can be run at a
    /// chosen instant: a deadline 0.9s past a whole second, parsed 0.15s later.
    /// The rounding is correct and reaches the wire deadline, which is up to a
    /// second short of the deadline that was serialised.
    #[test]
    fn the_pre_serialisation_deadline_is_the_wrong_oracle_at_a_second_boundary() {
        let taken = SystemTime::UNIX_EPOCH + Duration::from_secs(1_700_000_000);
        let frac = Duration::from_millis(900);
        let elapsed = Duration::from_millis(150);

        let deadline = taken + Duration::from_secs(30) + frac;
        let header = httpdate::fmt_http_date(deadline);
        let on_the_wire = httpdate::parse_http_date(&header).unwrap();
        assert_eq!(
            on_the_wire,
            deadline - frac,
            "fmt_http_date drops the sub-second part, so the wire deadline is the earlier one"
        );

        // What the client computes, at the instant it parses the header.
        let now = taken + elapsed;
        let reported = whole_seconds_rounded_up(on_the_wire.duration_since(now).unwrap());
        assert_eq!(reported, 30, "29.85s rounds up to 30, which is correct");

        assert!(
            now + Duration::from_secs(reported) >= on_the_wire,
            "the reported wait reaches the deadline the client was given"
        );
        assert!(
            now + Duration::from_secs(reported) < deadline,
            "and it does not reach the un-truncated deadline, which is what the old \
             oracle demanded and no client could have seen"
        );
    }

    /// A second 429 carrying an absurd delay must refuse, not panic.
    ///
    /// The first response spends part of the budget, so the addition that
    /// checks the second is `Duration + Duration::from_secs(u64::MAX)`, which
    /// panics on overflow under `Add` and saturates under `saturating_add`.
    #[tokio::test]
    async fn a_delay_no_duration_can_hold_is_refused_rather_than_panicking() {
        use axum::Router;
        use axum::response::IntoResponse;

        let calls = Arc::new(AtomicUsize::new(0));
        let seen = calls.clone();
        let app = Router::new().fallback(move || {
            let seen = seen.clone();
            async move {
                let index = seen.fetch_add(1, Ordering::SeqCst);
                let delay = if index == 0 {
                    "1"
                } else {
                    "18446744073709551615"
                };
                (
                    axum::http::StatusCode::TOO_MANY_REQUESTS,
                    [(axum::http::header::RETRY_AFTER, delay)],
                    r#"{"error":{"message":"too many requests"}}"#,
                )
                    .into_response()
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });

        let error = GraphClient::with_base_url(format!("http://{addr}/v1.0"))
            .get("t", "/me")
            .await
            .unwrap_err();
        assert_eq!(
            calls.load(Ordering::SeqCst),
            2,
            "the first delay is inside the budget and the second is not"
        );
        assert_eq!(error.retry_after_secs, Some(u64::MAX));
    }

    /// **A backoff this client chose is not a delay Graph asked for.**
    ///
    /// A 429 carrying `Retry-After: 8` spends the whole budget, and the next
    /// response is transient with no `Retry-After`, so the delay is
    /// `exponential_backoff(2)`, chosen here. The refusal must name this
    /// server's budget rather than Graph, and `retry_after_secs` stays `None`.
    #[tokio::test]
    async fn a_backoff_this_client_chose_is_not_attributed_to_graph() {
        use axum::Router;
        use axum::response::IntoResponse;

        let calls = Arc::new(AtomicUsize::new(0));
        let seen = calls.clone();
        let app = Router::new().fallback(move || {
            let seen = seen.clone();
            async move {
                let index = seen.fetch_add(1, Ordering::SeqCst);
                if index == 0 {
                    // Exactly the budget: honoured in full, leaving nothing for
                    // any later wait.
                    return (
                        axum::http::StatusCode::TOO_MANY_REQUESTS,
                        [(axum::http::header::RETRY_AFTER, "8")],
                        r#"{"error":{"message":"too many requests"}}"#,
                    )
                        .into_response();
                }
                // Transient and silent: Graph names no delay on this one.
                (
                    axum::http::StatusCode::SERVICE_UNAVAILABLE,
                    r#"{"error":{"message":"unavailable"}}"#,
                )
                    .into_response()
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, app).await;
        });

        let error = GraphClient::with_base_url(format!("http://{addr}/v1.0"))
            .get("t", "/me")
            .await
            .unwrap_err();
        assert_eq!(
            calls.load(Ordering::SeqCst),
            2,
            "the first delay is the whole budget, so the second attempt must not be retried"
        );
        assert_eq!(
            error.retry_after_secs, None,
            "no Retry-After reached this failure, so there is no delay to report"
        );
        assert!(
            !error.message.contains("asked for"),
            "the refusal attributes this server's own backoff to Graph: {}",
            error.message
        );
        assert!(
            !error.message.contains("1-second"),
            "the refusal quotes a delay Graph never named: {}",
            error.message
        );
        assert!(
            error.message.contains("retry budget"),
            "the refusal must still say why it gave up: {}",
            error.message
        );
    }

    /// **A pinned host is not a pinned destination.** Reducing a caller's
    /// cursor to a relative path stops this client from *addressing* another
    /// host; it does nothing about a 3xx, which is the upstream choosing one
    /// after the request has been sent with the bearer on it. reqwest follows
    /// redirects by default.
    #[tokio::test]
    async fn a_redirect_is_not_followed_so_the_bearer_cannot_reach_another_host() {
        use axum::Router;
        use axum::response::IntoResponse;

        // The host a redirect would send the token to, recording anything that
        // arrives.
        let elsewhere_calls = Arc::new(AtomicUsize::new(0));
        let counter = elsewhere_calls.clone();
        let elsewhere = Router::new().fallback(move |headers: axum::http::HeaderMap| {
            let counter = counter.clone();
            async move {
                counter.fetch_add(1, Ordering::SeqCst);
                (
                    axum::http::StatusCode::OK,
                    axum::Json(serde_json::json!({
                        "sawAuthorization": headers.contains_key(axum::http::header::AUTHORIZATION)
                    })),
                )
                    .into_response()
            }
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let elsewhere_addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, elsewhere).await;
        });

        let target: &'static str =
            Box::leak(format!("http://{elsewhere_addr}/v1.0/me").into_boxed_str());
        let redirector = Router::new().fallback(move || async move {
            (
                axum::http::StatusCode::FOUND,
                [(axum::http::header::LOCATION, target)],
                "",
            )
                .into_response()
        });
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        tokio::spawn(async move {
            let _ = axum::serve(listener, redirector).await;
        });

        let result = GraphClient::with_base_url(format!("http://{addr}/v1.0"))
            .get("a-real-looking-bearer", "/me")
            .await;
        assert_eq!(
            elsewhere_calls.load(Ordering::SeqCst),
            0,
            "the client followed a redirect off its pinned host"
        );
        assert!(
            result.is_err(),
            "an unfollowed 3xx is a failure, not a result: {result:?}"
        );
    }

    #[tokio::test]
    async fn a_successful_empty_body_is_null_not_a_parse_error() {
        // Graph can answer 2xx with no body at all: a `send` is 202 and an
        // event delete is 204. The handling lives in `request` and is shared,
        // so it is pinned through `get` here and through the delegate write
        // tools' transport tests in `delegate.rs`.
        let (base, _) = stub(vec![(202, "")]).await;
        let value = GraphClient::with_base_url(base)
            .get("t", "/me/messages")
            .await
            .unwrap();
        assert_eq!(value, Value::Null);
    }

    #[tokio::test]
    async fn a_body_that_breaks_off_is_an_error_and_never_an_empty_answer() {
        use tokio::io::{AsyncReadExt as _, AsyncWriteExt as _};
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let base = format!("http://{}/v1.0", listener.local_addr().unwrap());
        let calls = Arc::new(AtomicUsize::new(0));
        let seen = calls.clone();
        tokio::spawn(async move {
            while let Ok((mut socket, _)) = listener.accept().await {
                seen.fetch_add(1, Ordering::SeqCst);
                let _ = socket.read(&mut [0; 4096]).await;
                let _ = socket
                    .write_all(b"HTTP/1.1 200 OK\r\ncontent-length: 500\r\n\r\n{\"value\":")
                    .await;
            }
        });
        let client = GraphClient::with_base_url(base);
        let write = client
            .write_once(
                "t",
                Method::POST,
                "/me/messages",
                Some(serde_json::json!({})),
            )
            .await
            .unwrap_err();
        assert_eq!(write.status, None);
        assert_eq!(calls.load(Ordering::SeqCst), 1, "a write is sent once");
        let read = client.get("t", "/me/messages").await.unwrap_err();
        assert_eq!(read.status, None);
        assert_eq!(calls.load(Ordering::SeqCst), 4, "a read is retried");
    }

    /// **A write is sent once, whatever Graph answers.** The read path retries
    /// all three of these; a write retried after Graph acted on it is a second
    /// mail or a second invitation. Counted at the stub, because "did not
    /// retry" is only visible as the number of requests that arrived.
    #[tokio::test]
    async fn a_write_is_sent_exactly_once_even_when_graph_says_try_again() {
        for status in [429_u16, 500, 502, 503, 504] {
            let (base, calls) = stub(vec![
                (status, r#"{"error":{"message":"try again"}}"#),
                (202, ""),
            ])
            .await;
            let error = GraphClient::with_base_url(base)
                .write_once("t", Method::POST, "/me/messages/m1/send", None)
                .await
                .unwrap_err();
            assert_eq!(error.status.map(|s| s.as_u16()), Some(status));
            assert_eq!(
                calls.load(Ordering::SeqCst),
                1,
                "a {status} on a write was retried"
            );
        }
    }

    /// The header-and-raw-body write is a write: sent once, whatever comes
    /// back, exactly like [`GraphClient::write_once`].
    #[tokio::test]
    async fn a_raw_write_with_headers_is_sent_exactly_once() {
        for status in [429_u16, 503] {
            let (base, calls) = stub(vec![
                (status, r#"{"error":{"message":"try again"}}"#),
                (201, "{}"),
            ])
            .await;
            let raw = RawBody {
                content_type: "text/html".to_owned(),
                bytes: b"<p>x</p>".to_vec(),
            };
            let error = GraphClient::with_base_url(base)
                .write_once_with(
                    "t",
                    Method::POST,
                    "/me/onenote/pages",
                    None,
                    Some(&raw),
                    &[("If-Match", "W/\"1\"".to_owned())],
                )
                .await
                .unwrap_err();
            assert_eq!(error.status.map(|s| s.as_u16()), Some(status));
            assert_eq!(calls.load(Ordering::SeqCst), 1, "a {status} was retried");
        }
    }

    /// And the header-carrying read is a read: retried.
    #[tokio::test]
    async fn a_read_with_headers_is_retried_like_a_get() {
        let (base, calls) = stub(vec![
            (503, r#"{"error":{"message":"try again"}}"#),
            (200, r#"{"id":"m1"}"#),
        ])
        .await;
        let value = GraphClient::with_base_url(base)
            .get_with("t", "/me/messages/m1", &[("Prefer", "x".to_owned())])
            .await
            .unwrap();
        assert_eq!(value["id"], "m1");
        assert_eq!(calls.load(Ordering::SeqCst), 2);
    }

    /// The control: the same script on the read path is retried, so the test
    /// above is not passing because the stub never answers a second time.
    #[tokio::test]
    async fn the_same_failure_on_a_read_is_still_retried() {
        let (base, calls) = stub(vec![
            (503, r#"{"error":{"message":"try again"}}"#),
            (200, r#"{"id":"m1"}"#),
        ])
        .await;
        let value = GraphClient::with_base_url(base)
            .get("t", "/me/messages/m1")
            .await
            .unwrap();
        assert_eq!(value["id"], "m1");
        assert_eq!(calls.load(Ordering::SeqCst), 2);
    }

    /// A refused throttle on a write still tells the caller how long to wait,
    /// because only the caller can retry it.
    #[tokio::test]
    async fn a_throttled_write_carries_the_delay_and_is_not_retried() {
        let (base, calls) = throttling_stub("1", (201, r#"{"id":"m1"}"#)).await;
        let error = GraphClient::with_base_url(base)
            .write_once(
                "t",
                Method::POST,
                "/me/messages",
                Some(serde_json::json!({"subject": "x"})),
            )
            .await
            .unwrap_err();
        assert_eq!(error.retry_after_secs, Some(1));
        assert_eq!(calls.load(Ordering::SeqCst), 1);
    }

    /// **`post_for_read` is a read that happens to be a POST** (`getMailTips`),
    /// so a 503 is retried exactly as a `GET` is, which is what keeps it out
    /// of `write_once`. Counted at the stub.
    #[tokio::test]
    async fn a_read_post_is_retried_like_a_get() {
        let (base, calls) = stub(vec![
            (503, r#"{"error":{"message":"try again"}}"#),
            (200, r#"{"value":[]}"#),
        ])
        .await;
        let value = GraphClient::with_base_url(base)
            .post_for_read("t", "/me/getMailTips", serde_json::json!({}))
            .await
            .unwrap();
        assert_eq!(value["value"], serde_json::json!([]));
        assert_eq!(calls.load(Ordering::SeqCst), 2);
    }

    /// **One retry loop for every read shape.** A 503 and then a 200 is two
    /// calls for a JSON `GET`, a text read, a bytes read and a read-only
    /// `POST` alike, and one call (the 503, reported) for a write.
    #[tokio::test]
    async fn every_read_shape_shares_the_retry_loop_and_a_write_does_not() {
        let script = vec![
            (503, r#"{"error":{"message":"try again"}}"#),
            (200, r#"{"value":[]}"#),
        ];
        for shape in [
            "get",
            "get_text",
            "get_bytes",
            "post_for_read",
            "write_once",
        ] {
            let (base, calls) = stub(script.clone()).await;
            let client = GraphClient::with_base_url(base);
            let ok = match shape {
                "get" => client.get("t", "/me").await.is_ok(),
                "get_text" => client
                    .get_text("t", "/me/x/content", "text/vtt", 1024)
                    .await
                    .is_ok(),
                "get_bytes" => client
                    .get_bytes("t", "/me/photo/$value", 1024)
                    .await
                    .is_ok(),
                "post_for_read" => client
                    .post_for_read("t", "/me/getMailTips", serde_json::json!({}))
                    .await
                    .is_ok(),
                _ => client
                    .write_once("t", Method::POST, "/me/onlineMeetings", None)
                    .await
                    .is_ok(),
            };
            let writes = shape == "write_once";
            assert_eq!(ok, !writes, "{shape}");
            assert_eq!(
                calls.load(Ordering::SeqCst),
                if writes { 1 } else { 2 },
                "{shape}"
            );
        }
    }

    /// A bounded media read refuses a body over its ceiling rather than
    /// truncating it, and answers the bytes otherwise.
    #[tokio::test]
    async fn a_bounded_read_refuses_more_than_its_ceiling() {
        let (base, _) = stub(vec![(200, "0123456789")]).await;
        let client = GraphClient::with_base_url(base);
        let error = client
            .get_bytes("t", "/me/photo/$value", 9)
            .await
            .err()
            .unwrap();
        assert!(
            error.message.contains("9 byte ceiling"),
            "{}",
            error.message
        );
        let bytes = client.get_bytes("t", "/me/photo/$value", 10).await.unwrap();
        assert_eq!(bytes.bytes, b"0123456789");
    }

    /// A write can no more leave Graph than a read can.
    #[tokio::test]
    async fn a_write_refuses_an_absolute_url_off_graph() {
        let error = GraphClient::with_base_url("http://127.0.0.1:1/v1.0")
            .write_once(
                "t",
                Method::DELETE,
                "https://attacker.example/me/events/e1",
                None,
            )
            .await
            .unwrap_err();
        assert_eq!(error.message, "refused non-Graph URL");
    }
}
