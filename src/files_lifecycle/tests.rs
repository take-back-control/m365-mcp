//! Transport tests for the file lifecycle tools.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};

use axum::Router;
use axum::http::{HeaderMap, Method, StatusCode, Uri, header};
use base64::Engine;
use serde_json::{Value, json};

use super::{CHUNK_UNIT, MAX_CHUNK_BYTES};
use crate::config::Families;
use crate::delegate::tests::family_stub;
use crate::mailbox_settings::tests::{JORDAN, LENA, shared_endpoint};

fn on() -> Families {
    crate::family::alone("files_write")
}

fn b64(bytes: &[u8]) -> String {
    base64::engine::general_purpose::STANDARD.encode(bytes)
}

fn calls() -> Vec<(&'static str, Value, &'static str, &'static str)> {
    vec![
        (
            "restore_file_version",
            json!({"drive_id": "b!d", "item_id": "01A", "version_id": "3.0"}),
            "POST",
            "/v1.0/drives/b!d/items/01A/versions/3.0/restoreVersion",
        ),
        (
            "checkout_file",
            json!({"item_id": "01A"}),
            "POST",
            "/v1.0/me/drive/items/01A/checkout",
        ),
        (
            "checkin_file",
            json!({"item_id": "01A"}),
            "POST",
            "/v1.0/me/drive/items/01A/checkin",
        ),
        (
            "discard_checkout",
            json!({"drive_id": "b!d", "item_id": "01A"}),
            "POST",
            "/v1.0/drives/b!d/items/01A/discardCheckout",
        ),
        (
            "update_item_permission",
            json!({"drive_id": "b!d", "item_id": "01A", "permission_id": "aGk", "role": "read"}),
            "PATCH",
            "/v1.0/drives/b!d/items/01A/permissions/aGk",
        ),
        (
            "remove_item_permission",
            json!({"item_id": "01A", "permission_id": "aGk"}),
            "DELETE",
            "/v1.0/me/drive/items/01A/permissions/aGk",
        ),
        (
            "follow_item",
            json!({"drive_id": "b!d", "item_id": "01A"}),
            "POST",
            "/v1.0/drives/b!d/items/01A/follow",
        ),
        (
            "unfollow_item",
            json!({"item_id": "01A"}),
            "DELETE",
            "/v1.0/me/drive/following/01A",
        ),
        (
            "list_followed_items",
            json!({}),
            "GET",
            "/v1.0/me/drive/following",
        ),
    ]
}

/// Own access on every mount: one request to the path the tool names, as
/// The principal on his own mount and as the delegate or the principal on the shared endpoint.
#[tokio::test]
async fn every_lifecycle_call_uses_the_callers_own_access_on_every_mount() {
    for (tool, arguments, method, target) in calls() {
        for (delegate, who) in [
            (None, JORDAN),
            (Some(shared_endpoint()), LENA),
            (Some(shared_endpoint()), JORDAN),
        ] {
            let (graph, session) = family_stub(
                vec![(200, json!({"id": "01A", "value": []}))],
                delegate,
                Some(who),
                on(),
            )
            .await;
            session
                .call(tool, arguments.clone())
                .await
                .unwrap_or_else(|error| panic!("{tool} as {who}: {error}"));
            let seen = graph.seen();
            assert_eq!(seen.len(), 1, "{tool}: {seen:?}");
            assert_eq!(seen[0].method, method, "{tool}");
            assert_eq!(
                seen[0].target.split('?').next().unwrap(),
                target,
                "{tool} as {who}"
            );
        }
    }
}

#[tokio::test]
async fn checkin_and_permission_changes_send_exactly_their_fields() {
    let (graph, session) = family_stub(vec![(204, Value::Null)], None, Some(JORDAN), on()).await;
    session
        .expect(
            "checkin_file",
            json!({"item_id": "01A", "comment": "final figures", "check_in_as": "Published"}),
        )
        .await;
    assert_eq!(
        graph.seen()[0].json(),
        json!({"comment": "final figures", "checkInAs": "published"})
    );
    let (graph, session) = family_stub(
        vec![(200, json!({"id": "aGk", "roles": ["write"]}))],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    session
        .expect(
            "update_item_permission",
            json!({"item_id": "01A", "permission_id": "aGk", "role": "WRITE"}),
        )
        .await;
    assert_eq!(graph.seen()[0].json(), json!({"roles": ["write"]}));
}

#[tokio::test]
async fn a_bad_lifecycle_call_is_refused_before_any_request() {
    let cases = [
        (
            "restore_file_version",
            json!({"item_id": "01A", "version_id": "../1"}),
        ),
        (
            "checkin_file",
            json!({"item_id": "01A", "check_in_as": "draft"}),
        ),
        (
            "checkin_file",
            json!({"item_id": "01A", "comment": "a\u{0}"}),
        ),
        (
            "checkin_file",
            json!({"item_id": "01A", "comment": "x".repeat(1001)}),
        ),
        (
            "update_item_permission",
            json!({"item_id": "01A", "permission_id": "aGk", "role": "owner"}),
        ),
        (
            "remove_item_permission",
            json!({"item_id": "01A", "permission_id": "a/b"}),
        ),
        ("unfollow_item", json!({"item_id": "01A?x"})),
        (
            "start_upload_session",
            json!({"name": "big.bin", "size": 0}),
        ),
        (
            "start_upload_session",
            json!({"name": "big.bin", "size": super::MAX_SESSION_BYTES + 1}),
        ),
        (
            "start_upload_session",
            json!({"name": "a/b.bin", "size": 10}),
        ),
        (
            "start_upload_session",
            json!({"name": ".hidden", "size": 10}),
        ),
        (
            "start_upload_session",
            json!({"name": "x.bin", "size": 10, "conflict_behavior": "merge"}),
        ),
        (
            "upload_file_chunk",
            json!({"session": "nl_unknown", "offset": 0, "content_base64": "AA=="}),
        ),
        ("checkout_file", json!({"item_id": "01A", "user": "x"})),
    ];
    for (tool, arguments) in cases {
        let (graph, session) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), on()).await;
        assert!(
            session.call(tool, arguments.clone()).await.is_err(),
            "{tool} {arguments}"
        );
        assert!(graph.seen().is_empty(), "{tool} {arguments} reached Graph");
    }
}

#[tokio::test]
async fn an_unconfirmed_lifecycle_write_is_unknown_and_not_retried() {
    for (tool, arguments, method, _) in calls() {
        if method == "GET" {
            continue;
        }
        let (graph, session) = family_stub(vec![(503, json!({}))], None, Some(JORDAN), on()).await;
        let error = session.call(tool, arguments).await.unwrap_err();
        assert!(error.contains("outcome is unknown"), "{tool}: {error}");
        assert_eq!(graph.seen().len(), 1, "{tool} retried");
    }
}

// ---------------------------------------------------------------------------
// Upload sessions.
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
struct Upload {
    method: String,
    target: String,
    headers: Vec<(String, String)>,
    length: usize,
}

impl Upload {
    fn header(&self, name: &str) -> Option<&str> {
        self.headers
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case(name))
            .map(|(_, value)| value.as_str())
    }
}

/// The SharePoint upload host: records each request and answers a script.
async fn upload_host(script: Vec<(u16, Value)>) -> (String, Arc<Mutex<Vec<Upload>>>) {
    let seen = Arc::new(Mutex::new(Vec::new()));
    let recorder = Arc::clone(&seen);
    let script = Arc::new(script);
    let calls = Arc::new(AtomicUsize::new(0));
    let app = Router::new()
        .fallback(
            move |method: Method, uri: Uri, headers: HeaderMap, body: axum::body::Bytes| {
                let recorder = Arc::clone(&recorder);
                let script = Arc::clone(&script);
                let index = calls.fetch_add(1, Ordering::SeqCst).min(script.len() - 1);
                async move {
                    recorder.lock().unwrap().push(Upload {
                        method: method.to_string(),
                        target: uri.to_string(),
                        headers: headers
                            .iter()
                            .map(|(name, value)| {
                                (
                                    name.as_str().to_owned(),
                                    value.to_str().unwrap_or_default().to_owned(),
                                )
                            })
                            .collect(),
                        length: body.len(),
                    });
                    let (status, body) = &script[index];
                    (
                        StatusCode::from_u16(*status).unwrap(),
                        [(header::CONTENT_TYPE, "application/json")],
                        body.to_string(),
                    )
                }
            },
        )
        .layer(axum::extract::DefaultBodyLimit::disable());
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let addr = listener.local_addr().unwrap();
    tokio::spawn(async move {
        let _ = axum::serve(listener, app).await;
    });
    (format!("http://{addr}"), seen)
}

/// The whole flow: Graph creates the session, its upload link stays on the
/// server, each chunk goes to the upload host with its range and **without
/// the bearer**, and the last chunk returns the file.
#[tokio::test]
async fn a_large_file_uploads_in_chunks_to_a_link_the_caller_never_sees() {
    let size = (CHUNK_UNIT + 10) as u64;
    let (host, uploads) = upload_host(vec![
        (
            202,
            json!({"nextExpectedRanges": [format!("{CHUNK_UNIT}-")]}),
        ),
        (201, json!({"id": "01NEW", "name": "big.bin", "size": size})),
    ])
    .await;
    let link = format!("{host}/upload/secret-session-token");
    let (graph, session) = family_stub(
        vec![(
            200,
            json!({"uploadUrl": link, "expirationDateTime": "2026-11-18T00:00:00Z"}),
        )],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    let started = session
        .expect(
            "start_upload_session",
            json!({"drive_id": "b!d", "parent_id": "01P", "name": "big file.bin", "size": size}),
        )
        .await;
    let seen = graph.seen();
    assert_eq!(seen[0].method, "POST");
    assert_eq!(
        seen[0].target,
        "/v1.0/drives/b!d/items/01P:/big%20file.bin:/createUploadSession"
    );
    assert_eq!(
        seen[0].json(),
        json!({"item": {"@microsoft.graph.conflictBehavior": "fail"}})
    );
    assert!(
        !started.to_string().contains("secret-session-token"),
        "{started}"
    );
    assert_eq!(started["chunkBytes"], json!(MAX_CHUNK_BYTES));
    let handle = started["session"].as_str().unwrap().to_owned();

    let first = session
        .expect(
            "upload_file_chunk",
            json!({"session": handle, "offset": 0, "content_base64": b64(&vec![7u8; CHUNK_UNIT])}),
        )
        .await;
    assert_eq!(first["complete"], json!(false));
    assert_eq!(first["nextOffset"], json!(CHUNK_UNIT));
    let last = session
        .expect(
            "upload_file_chunk",
            json!({"session": handle, "offset": CHUNK_UNIT, "content_base64": b64(&[1u8; 10])}),
        )
        .await;
    assert_eq!(last["complete"], json!(true));
    assert_eq!(last["item"]["id"], json!("01NEW"));
    let uploads = uploads.lock().unwrap().clone();
    assert_eq!(uploads.len(), 2);
    assert_eq!(uploads[0].method, "PUT");
    assert_eq!(uploads[0].target, "/upload/secret-session-token");
    assert_eq!(
        uploads[0].header("content-range"),
        Some(format!("bytes 0-{}/{size}", CHUNK_UNIT - 1).as_str())
    );
    assert_eq!(uploads[0].length, CHUNK_UNIT);
    assert_eq!(
        uploads[1].header("content-range"),
        Some(format!("bytes {CHUNK_UNIT}-{}/{size}", size - 1).as_str())
    );
    for upload in &uploads {
        assert!(
            upload.header("authorization").is_none(),
            "the bearer went to the upload host"
        );
    }
    assert_eq!(graph.seen().len(), 1, "chunks never go to Graph");
}

/// A chunk that breaks Microsoft's fragment rule or runs past the file is
/// refused before anything is sent; status and cancel reach the upload
/// host; an unanswered chunk is an unknown outcome and is not retried; a
/// session that is gone may have been finished, so it is not "cancelled".
#[tokio::test]
async fn chunks_are_checked_and_status_and_cancel_reach_the_upload_host() {
    let size = (2 * CHUNK_UNIT) as u64;
    let (host, uploads) = upload_host(vec![
        (
            200,
            json!({"nextExpectedRanges": ["0-"], "expirationDateTime": "x"}),
        ),
        (503, json!({})),
        (204, Value::Null),
        (404, json!({})),
    ])
    .await;
    let (_, session) = family_stub(
        vec![(200, json!({"uploadUrl": format!("{host}/u/1")}))],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    let handle = session
        .expect(
            "start_upload_session",
            json!({"name": "x.bin", "size": size}),
        )
        .await["session"]
        .as_str()
        .unwrap()
        .to_owned();
    for (offset, bytes) in [
        (0, vec![0u8; CHUNK_UNIT - 1]),
        (CHUNK_UNIT, vec![0u8; CHUNK_UNIT + 1]),
        (2 * CHUNK_UNIT, vec![0u8; 1]),
        (0, vec![0u8; MAX_CHUNK_BYTES + CHUNK_UNIT]),
    ] {
        assert!(
            session
                .call(
                    "upload_file_chunk",
                    json!({"session": handle, "offset": offset, "content_base64": b64(&bytes)})
                )
                .await
                .is_err(),
            "offset {offset} len {}",
            bytes.len()
        );
    }
    assert!(uploads.lock().unwrap().is_empty(), "a bad chunk was sent");
    let status = session
        .expect("upload_session_status", json!({"session": handle}))
        .await;
    assert_eq!(status["nextOffset"], json!(0));
    let error = session
        .call(
            "upload_file_chunk",
            json!({"session": handle, "offset": 0, "content_base64": b64(&vec![0u8; CHUNK_UNIT])}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("outcome is unknown"), "{error}");
    session
        .expect("cancel_upload_session", json!({"session": handle}))
        .await;
    let gone = session
        .call("cancel_upload_session", json!({"session": handle}))
        .await
        .unwrap_err();
    assert!(gone.contains("it was finished"), "{gone}");
    let uploads = uploads.lock().unwrap().clone();
    let methods: Vec<&str> = uploads
        .iter()
        .map(|upload| upload.method.as_str())
        .collect();
    assert_eq!(methods, ["GET", "PUT", "DELETE", "DELETE"]);
}

/// An upload link off SharePoint is never kept or written to.
#[tokio::test]
async fn an_upload_link_off_sharepoint_is_refused() {
    let (_, session) = family_stub(
        vec![(200, json!({"uploadUrl": "https://evil.example/upload"}))],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    let error = session
        .call("start_upload_session", json!({"name": "x.bin", "size": 10}))
        .await
        .unwrap_err();
    assert!(error.contains("SharePoint host"), "{error}");
}

#[tokio::test]
async fn followed_items_page_with_a_handle() {
    let next = "https://graph.microsoft.com/v1.0/me/drive/following?$skiptoken=abc";
    let (graph, session) = family_stub(
        vec![
            (
                200,
                json!({"value": [{"id": "01A", "name": "Plan.docx"}], "@odata.nextLink": next}),
            ),
            (200, json!({"value": [{"id": "01B", "name": "Notes.docx"}]})),
        ],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    let first = session.expect("list_followed_items", json!({})).await;
    assert_eq!(first["complete"], json!(false));
    let handle = first["next_link"].as_str().unwrap().to_owned();
    assert!(handle.starts_with("nl_"));
    let second = session
        .expect("list_followed_items", json!({"next_link": handle}))
        .await;
    assert_eq!(second["complete"], json!(true));
    assert_eq!(
        graph.seen()[1].target,
        "/v1.0/me/drive/following?$skiptoken=abc"
    );
    assert!(
        first["items"][0]["name"]
            .as_str()
            .unwrap()
            .starts_with("<email:name")
    );
}
