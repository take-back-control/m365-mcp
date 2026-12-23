//! A bound on what a `/mcp` request body may cost before anything reads it.
//!
//! rmcp's streamable HTTP service limits only the size of a body, and axum's
//! `DefaultBodyLimit` only applies to extractors, which a nested service never
//! uses. So one allowlisted caller could keep any number of slow POSTs open,
//! even under a made-up `Mcp-Session-Id` that skips session admission, and the
//! process would hold them all in memory. This middleware reads the body
//! itself, under three bounds, and hands rmcp a body that is already in memory:
//!
//! - **size**: [`MAX_BODY_BYTES`], above the largest legitimate tool call
//!   (a 4 MiB upload is about 5.6 MB of base64 in JSON);
//! - **time**: [`READ_DEADLINE`] for the whole body, so a slow drip cannot
//!   hold a slot forever;
//! - **concurrency**: at most [`MAX_CONCURRENT_READS`] bodies are being read
//!   at once, so the worst case is their product, not a function of traffic.

use std::sync::{Arc, LazyLock};
use std::time::Duration;

use axum::body::Body;
use axum::http::{HeaderValue, Request, StatusCode, header};
use axum::middleware::Next;
use axum::response::{IntoResponse, Response};
use tokio::sync::Semaphore;
use tracing::warn;

/// Above every inbound ceiling a tool has (4 MiB decoded, about 5.6 MB as
/// base64), with room for the JSON-RPC envelope.
pub const MAX_BODY_BYTES: usize = 8 * 1024 * 1024;
/// The whole body, start to end.
pub const READ_DEADLINE: Duration = Duration::from_secs(30);
/// Bodies being read at once; with [`MAX_BODY_BYTES`] this bounds the memory
/// request bodies can hold at 128 MiB.
pub const MAX_CONCURRENT_READS: usize = 16;
/// How long a request waits for a read slot before it is told to retry.
const SLOT_WAIT: Duration = Duration::from_secs(10);

static READS: LazyLock<Arc<Semaphore>> =
    LazyLock::new(|| Arc::new(Semaphore::new(MAX_CONCURRENT_READS)));

fn too_large() -> Response {
    warn!(
        endpoint = "mcp",
        limit = MAX_BODY_BYTES,
        "request body over the limit refused"
    );
    (
        StatusCode::PAYLOAD_TOO_LARGE,
        format!("the request body is over {MAX_BODY_BYTES} bytes\n"),
    )
        .into_response()
}

/// Reads the body under the three bounds, then passes it on in memory.
pub async fn bounded_body(request: Request<Body>, next: Next) -> Response {
    let declared = request
        .headers()
        .get(header::CONTENT_LENGTH)
        .and_then(|value| value.to_str().ok())
        .and_then(|value| value.parse::<u64>().ok());
    if declared.is_some_and(|length| length > MAX_BODY_BYTES as u64) {
        return too_large();
    }
    let Ok(Ok(slot)) = tokio::time::timeout(SLOT_WAIT, READS.clone().acquire_owned()).await else {
        warn!(endpoint = "mcp", "no request-body read slot free; refused");
        let mut response = (
            StatusCode::SERVICE_UNAVAILABLE,
            "too many request bodies being read; retry later\n",
        )
            .into_response();
        response
            .headers_mut()
            .insert(header::RETRY_AFTER, HeaderValue::from(5));
        return response;
    };
    let (parts, body) = request.into_parts();
    let bytes =
        match tokio::time::timeout(READ_DEADLINE, axum::body::to_bytes(body, MAX_BODY_BYTES)).await
        {
            Ok(Ok(bytes)) => bytes,
            Ok(Err(error)) => {
                // `to_bytes` reports the limit as an error whose source is
                // `LengthLimitError`; anything else is the client's stream failing.
                let over = std::error::Error::source(&error)
                    .is_some_and(<dyn std::error::Error>::is::<http_body_util::LengthLimitError>);
                if over {
                    return too_large();
                }
                warn!(endpoint = "mcp", "request body could not be read");
                return (
                    StatusCode::BAD_REQUEST,
                    "the request body could not be read\n",
                )
                    .into_response();
            }
            Err(_) => {
                warn!(
                    endpoint = "mcp",
                    "request body not received within the deadline"
                );
                return (
                    StatusCode::REQUEST_TIMEOUT,
                    "the request body did not arrive in time\n",
                )
                    .into_response();
            }
        };
    drop(slot);
    next.run(Request::from_parts(parts, Body::from(bytes)))
        .await
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]
mod tests {
    use super::*;
    use axum::Router;
    use axum::routing::post;
    use futures::stream;
    use tower::ServiceExt;

    fn app() -> Router {
        Router::new()
            .route(
                "/mcp",
                post(|body: axum::body::Bytes| async move { body.len().to_string() }),
            )
            // The extractor's own 2 MB default would answer first otherwise.
            .layer(axum::extract::DefaultBodyLimit::disable())
            .layer(axum::middleware::from_fn(bounded_body))
    }

    async fn answer(request: Request<Body>) -> (StatusCode, String) {
        let response = app().oneshot(request).await.unwrap();
        let status = response.status();
        let body = axum::body::to_bytes(response.into_body(), 1024)
            .await
            .unwrap();
        (status, String::from_utf8_lossy(&body).into_owned())
    }

    #[tokio::test]
    async fn a_body_within_the_limit_reaches_the_service_whole() {
        let body = vec![b'x'; 6 * 1024 * 1024];
        let (status, text) = answer(
            Request::post("/mcp")
                .body(Body::from(body.clone()))
                .unwrap(),
        )
        .await;
        assert_eq!(status, StatusCode::OK);
        assert_eq!(text, body.len().to_string());
    }

    #[tokio::test]
    async fn a_declared_length_over_the_limit_is_refused_unread() {
        let (status, _) = answer(
            Request::post("/mcp")
                .header(header::CONTENT_LENGTH, (MAX_BODY_BYTES + 1).to_string())
                .body(Body::empty())
                .unwrap(),
        )
        .await;
        assert_eq!(status, StatusCode::PAYLOAD_TOO_LARGE);
    }

    /// No `Content-Length`: the stream itself is cut at the limit, which is
    /// the case rmcp's unbounded `collect()` could not survive.
    #[tokio::test]
    async fn a_streamed_body_over_the_limit_is_cut_and_refused() {
        let chunk = axum::body::Bytes::from(vec![b'x'; 1024 * 1024]);
        let chunks = stream::iter(
            (0..=MAX_BODY_BYTES / chunk.len()).map(move |_| Ok::<_, std::io::Error>(chunk.clone())),
        );
        let (status, _) = answer(
            Request::post("/mcp")
                .body(Body::from_stream(chunks))
                .unwrap(),
        )
        .await;
        assert_eq!(status, StatusCode::PAYLOAD_TOO_LARGE);
    }

    #[tokio::test]
    async fn a_broken_stream_is_a_bad_request_not_a_size_refusal() {
        let chunks = stream::iter([
            Ok(axum::body::Bytes::from_static(b"{")),
            Err(std::io::Error::other("reset")),
        ]);
        let (status, _) = answer(
            Request::post("/mcp")
                .body(Body::from_stream(chunks))
                .unwrap(),
        )
        .await;
        assert_eq!(status, StatusCode::BAD_REQUEST);
    }

    /// The bound is only real if `/mcp` goes through it, and the router is
    /// built where no test can reach it without a live bearer. Read the
    /// source, as `nothing_builds_a_tool_result_except_the_one_function_that_wraps`
    /// does.
    #[test]
    fn the_mcp_router_reads_every_body_through_the_bound() {
        let main = include_str!("main.rs");
        let routes = main
            .split(concat!("fn ", "mcp_routes"))
            .nth(1)
            .and_then(|rest| rest.split("\n}\n").next())
            .unwrap();
        assert!(routes.contains(concat!("from_fn(body_limit::", "bounded_body)")));
        let bound = routes
            .find(concat!("body_limit::", "bounded_body"))
            .unwrap();
        let auth = routes.find(concat!("bearer", "_auth))")).unwrap();
        // Layers wrap outwards, so the bound sits inside authentication: an
        // anonymous caller is a 401 and never gets a read slot.
        assert!(bound < auth);
    }
}
