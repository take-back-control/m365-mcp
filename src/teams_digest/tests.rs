//! `teams_digest` through the MCP transport, against one stub that plays
//! Graph (`$batch` included) and Entra and records what it was asked.

use std::collections::HashMap;
use std::net::SocketAddr;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};

use axum::Router;
use axum::extract::State;
use axum::http::{HeaderMap, Method, StatusCode, Uri};
use base64::Engine;
use base64::engine::general_purpose::URL_SAFE_NO_PAD;
use chrono::{DateTime, TimeDelta, Utc};
use serde_json::{Value, json};

use super::*;
use crate::config::{Config, Families, parse_guest_tenants};
use crate::cursor::CursorStore;
use crate::graph::GraphClient;
use crate::guest::{GuestTokens, subject_key};
use crate::mcp::M365McpService;

const HOME_TID: &str = "00000001-0000-4000-8000-000000000001";
const FABRIKAM: &str = "00000003-0000-4000-8000-000000000003";
const TAILSPIN: &str = "00000004-0000-4000-8000-000000000004";
const CLIENT: &str = "00000000-0000-4000-8000-000000000001";
const JORDAN: &str = "jordan.example@example.net";
const CHAT_A: &str = "19:aaaa@thread.v2";
const CHAT_B: &str = "19:bbbb@thread.v2";
const CHAT_C: &str = "19:cccc@thread.v2";
const TEAM: &str = "6c1e2b3a-aaaa-bbbb-cccc-0123456789ab";
const CHANNEL: &str = "19:chan@thread.tacv2";

#[derive(Clone, Debug)]
struct Seen {
    method: String,
    target: String,
    authorization: Option<String>,
    body: String,
}

impl Seen {
    /// The sub-requests of a `$batch` POST, as `(id, url)`.
    fn batch(&self) -> Vec<(String, String)> {
        let body: Value = serde_json::from_str(&self.body).unwrap_or(Value::Null);
        body["requests"]
            .as_array()
            .map(|requests| {
                requests
                    .iter()
                    .map(|request| {
                        (
                            request["id"].as_str().unwrap_or_default().to_owned(),
                            request["url"].as_str().unwrap_or_default().to_owned(),
                        )
                    })
                    .collect()
            })
            .unwrap_or_default()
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
    fn graph(&self) -> Vec<Seen> {
        self.seen()
            .into_iter()
            .filter(|seen| seen.target.starts_with("/v1.0/"))
            .collect()
    }
    fn batches(&self) -> Vec<Seen> {
        self.graph()
            .into_iter()
            .filter(|seen| seen.method == "POST" && seen.target == "/v1.0/$batch")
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

/// Answers each sub-request of a `$batch` with `answer(url)`.
fn batch_answer(seen: &Seen, answer: impl Fn(&str) -> (u16, Value, Value)) -> Value {
    json!({
        "responses": seen.batch().into_iter().map(|(id, url)| {
            let (status, body, headers) = answer(&url);
            json!({"id": id, "status": status, "headers": headers, "body": body})
        }).collect::<Vec<_>>(),
    })
}

fn at(offset_minutes: i64) -> String {
    graph_time(Utc::now() + TimeDelta::minutes(offset_minutes))
}

fn chat(id: &str, preview_minutes: i64) -> Value {
    json!({
        "id": id,
        "chatType": "group",
        "topic": format!("Topic {id}"),
        "webUrl": format!("https://teams.microsoft.com/l/chat/{id}/0"),
        "lastMessagePreview": {"createdDateTime": at(preview_minutes)},
    })
}

fn message(id: &str, created_minutes: i64, modified_minutes: i64, html: &str) -> Value {
    json!({
        "id": id,
        "messageType": "message",
        "createdDateTime": at(created_minutes),
        "lastModifiedDateTime": at(modified_minutes),
        "deletedDateTime": null,
        "importance": "normal",
        "from": {"user": {"id": "u1", "displayName": "Sam Rivera"}},
        "body": {"contentType": "html", "content": html},
        "mentions": [],
        "attachments": [],
    })
}

/// The `$filter` floor a chat-messages sub-request asked for.
fn floor_of(url: &str) -> DateTime<Utc> {
    let parsed = url::Url::parse(&format!("https://graph.microsoft.com{url}")).unwrap();
    let filter = parsed
        .query_pairs()
        .find(|(key, _)| key == "$filter")
        .map(|(_, value)| value.into_owned())
        .unwrap();
    let raw = filter
        .strip_prefix("lastModifiedDateTime gt ")
        .unwrap()
        .split(' ')
        .next()
        .unwrap()
        .to_owned();
    DateTime::parse_from_rfc3339(&raw)
        .unwrap()
        .with_timezone(&Utc)
}

fn chat_of(url: &str) -> String {
    url.trim_start_matches("/me/chats/")
        .split('/')
        .next()
        .unwrap()
        .to_owned()
}

fn home_service(stub: &Stub) -> M365McpService {
    M365McpService::with_cursors(
        GraphClient::with_base_url(format!("{}/v1.0", stub.base)),
        CursorStore::default(),
    )
}

async fn home_session(stub: &Stub) -> crate::teams::tests::Session {
    crate::teams::tests::service_session(home_service(stub), Some(JORDAN)).await
}

fn since_hours(hours: i64) -> String {
    (Utc::now() - TimeDelta::hours(hours)).to_rfc3339()
}

// ---------------------------------------------------------------------------

#[tokio::test]
async fn active_chats_are_read_in_one_batch_and_only_new_messages_come_back() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            // Newest first, as asked; C has been quiet for three days.
            return (
                200,
                json!({"value": [chat(CHAT_A, -60), chat(CHAT_B, -180), chat(CHAT_C, -4320)]}),
            );
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    let body = if chat_of(url) == CHAT_A {
                        let mut new = message(
                            "1",
                            -60,
                            -60,
                            "<p>Can you <b>review</b> the <at id=\"0\">Jordan</at> deck?</p>\
                             <img src=\"https://graph.microsoft.com/v1.0/chats/c/messages/1/\
                             hostedContents/aWQ9MQ==/$value\">",
                        );
                        new["mentions"] = json!([{"id": 0, "mentionText": "Jordan"}]);
                        new["attachments"] = json!([{"id": "a", "name": "Charter.pptx",
                            "contentType": "reference",
                            "contentUrl": "https://example.sharepoint.com/x/Charter.pptx"}]);
                        let mut system = message("2", -59, -59, "");
                        system["messageType"] = json!("systemEventMessage");
                        json!({"value": [system, new]})
                    } else {
                        // Written before `since`, reacted to after it.
                        json!({"value": [message("3", -5000, -170, "old")]})
                    };
                    (200, body, json!({}))
                }),
            );
        }
        (404, json!({"error": {"message": "unexpected"}}))
    }))
    .await;
    let session = home_session(&stub).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(48), "include_channels": false}),
        )
        .await;

    let graph = stub.graph();
    assert_eq!(graph.len(), 2, "one chat page and one batch: {graph:?}");
    let chats_page = &graph[0].target;
    assert!(
        chats_page.contains("%24expand=lastMessagePreview"),
        "{chats_page}"
    );
    assert!(
        chats_page.contains("%24orderby=lastMessagePreview%2FcreatedDateTime+desc"),
        "{chats_page}"
    );
    let batch = stub.batches()[0].batch();
    assert_eq!(batch.len(), 2, "only the two active chats: {batch:?}");
    assert!(
        batch
            .iter()
            .all(|(_, url)| url.contains("%24filter=lastModifiedDateTime+gt+"))
    );
    assert!(batch.iter().all(|(_, url)| url.contains("%24top=50")));

    let home = &out["tenants"][0];
    assert_eq!(home["tenant"], "home");
    assert_eq!(home["status"], "ok");
    let conversations = home["conversations"].as_array().unwrap();
    assert_eq!(conversations.len(), 1, "{conversations:?}");
    let a = &conversations[0];
    assert_eq!(a["chatId"], CHAT_A);
    assert_eq!(a["messageCount"], 1);
    let first = &a["messages"][0];
    let body = first["body"].as_str().unwrap();
    assert!(body.contains("Can you review the Jordan deck?"), "{body}");
    assert!(!body.contains("<b>"), "{body}");
    assert!(
        body.starts_with("<email:message trust=\"external\">"),
        "{body}"
    );
    assert_eq!(first["hostedContentIds"], json!(["aWQ9MQ=="]));
    assert!(first["from"].as_str().unwrap().contains("Sam Rivera"));
    assert!(first["mentions"][0].as_str().unwrap().contains("Jordan"));
    assert!(
        first["attachments"][0]["name"]
            .as_str()
            .unwrap()
            .contains("Charter.pptx")
    );
    assert_eq!(home["coverage"]["skippedSystemOrDeleted"], 1);
    assert_eq!(home["coverage"]["olderMessagesUpdated"], 1);
    assert_eq!(home["coverage"]["chatDiscoveryComplete"], true);
    assert_eq!(home["coverage"]["channelsRead"], false);
    assert!(out["cursors"]["home"].as_str().unwrap().starts_with("nl_"));
    assert_eq!(out["returnedMessages"], 1);
    assert_eq!(out["truncated"], false);
}

#[tokio::test]
async fn the_cursor_resumes_from_the_last_run_and_never_repeats_a_message() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            // A's last message keeps moving (it is in the future of both
            // runs), so A is a candidate both times.
            return (200, json!({"value": [chat(CHAT_A, 30)]}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |_| {
                    (
                        200,
                        json!({"value": [message("1", -60, -60, "hello")]}),
                        json!({}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let service = home_service(&stub);
    let session = crate::teams::tests::service_session(service.clone(), Some(JORDAN)).await;
    let since = since_hours(48);
    let first = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false}),
        )
        .await;
    assert_eq!(first["returnedMessages"], 1);
    let cursors = first["cursors"].clone();

    let second = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "cursors": cursors}),
        )
        .await;
    assert_eq!(second["tenants"][0]["cursorStatus"], "resumed from cursor");
    assert_eq!(second["returnedMessages"], 0, "{second}");
    let batches = stub.batches();
    assert_eq!(batches.len(), 2);
    let first_floor = floor_of(&batches[0].batch()[0].1);
    let second_floor = floor_of(&batches[1].batch()[0].1);
    assert!(
        first_floor < Utc::now() - TimeDelta::hours(47),
        "the first run starts at since: {first_floor}"
    );
    assert!(
        second_floor > Utc::now() - TimeDelta::minutes(5),
        "the second run starts where the first stopped: {second_floor}"
    );

    // A cursor from another user is unknown, and that run starts from since.
    let other =
        crate::teams::tests::service_session(service, Some("lena.example@example.net")).await;
    let refused = other
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "cursors": second["cursors"]}),
        )
        .await;
    assert!(
        refused["tenants"][0]["cursorStatus"]
            .as_str()
            .unwrap()
            .contains("unknown or expired"),
        "{refused}"
    );
    assert_eq!(refused["returnedMessages"], 1);
}

#[tokio::test]
async fn twenty_five_active_chats_go_in_two_batches_of_twenty_and_five() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            let chats: Vec<Value> = (0..25)
                .map(|index| chat(&format!("19:c{index:02}@thread.v2"), -index - 1))
                .collect();
            return (200, json!({"value": chats}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    let id = chat_of(url);
                    (
                        200,
                        json!({"value": [message(&format!("m-{id}"), -30, -30, "hi")]}),
                        json!({}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(2), "include_channels": false}),
        )
        .await;
    let sizes: Vec<usize> = stub
        .batches()
        .iter()
        .map(|seen| seen.batch().len())
        .collect();
    assert_eq!(sizes, vec![20, 5]);
    assert_eq!(out["returnedMessages"], 25);
    assert_eq!(
        out["tenants"][0]["conversations"].as_array().unwrap().len(),
        25
    );
}

/// Three chats, one of them so large that no batch with it can be read: the
/// others still come back, and the large one is named as failed.
#[tokio::test]
async fn a_batch_that_is_too_large_is_asked_for_in_halves() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            let chats = [chat(CHAT_A, -5), chat(CHAT_B, -6), chat(CHAT_C, -7)];
            return (200, json!({"value": chats}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    let id = chat_of(url);
                    let text = if id == CHAT_B {
                        "x".repeat(17 * 1024 * 1024)
                    } else {
                        "hi".to_owned()
                    };
                    let messages = [message(&format!("m-{id}"), -30, -30, &text)];
                    (200, json!({"value": messages}), json!({}))
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(2), "include_channels": false}),
        )
        .await;
    assert_eq!(out["returnedMessages"], 2, "{out}");
    assert!(out.to_string().contains("larger than 16 MB"), "{out}");
}

#[tokio::test]
async fn a_throttled_sub_request_is_sent_again_after_the_delay_graph_named() {
    let posts = Arc::new(AtomicUsize::new(0));
    let counter = posts.clone();
    let stub = stub(Arc::new(move |seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": [chat(CHAT_A, -5), chat(CHAT_B, -6)]}));
        }
        if seen.target == "/v1.0/$batch" {
            let round = counter.fetch_add(1, Ordering::SeqCst);
            return (
                200,
                batch_answer(seen, |url| {
                    if round == 0 && chat_of(url) == CHAT_B {
                        return (
                            429,
                            json!({"error": {"message": "Too many requests"}}),
                            json!({"Retry-After": "1"}),
                        );
                    }
                    (
                        200,
                        json!({"value": [message("1", -5, -5, "hi")]}),
                        json!({}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(1), "include_channels": false}),
        )
        .await;
    let batches = stub.batches();
    assert_eq!(batches.len(), 2, "one retry round");
    let retried = batches[1].batch();
    assert_eq!(retried.len(), 1, "only the throttled request: {retried:?}");
    assert_eq!(chat_of(&retried[0].1), CHAT_B);
    assert_eq!(out["returnedMessages"], 2);
    assert_eq!(out["tenants"][0]["errors"], json!([]));
}

#[tokio::test]
async fn a_sub_request_still_throttled_keeps_its_floor_and_says_when_to_come_back() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": [chat(CHAT_A, -5)]}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |_| {
                    (
                        429,
                        json!({"error": {"message": "Too many requests"}}),
                        json!({"retry-after": "60"}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let since = since_hours(1);
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false}),
        )
        .await;
    assert_eq!(stub.batches().len(), 1, "60 s is over the budget: no retry");
    let error = &out["tenants"][0]["errors"][0];
    assert_eq!(error["chatId"], CHAT_A);
    assert_eq!(error["error"]["status"], 429);
    assert_eq!(error["error"]["retryAfterSecs"], 60);

    session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "cursors": out["cursors"]}),
        )
        .await;
    let batches = stub.batches();
    let floor = floor_of(&batches[1].batch()[0].1);
    assert!(
        floor < Utc::now() - TimeDelta::minutes(55),
        "the throttled chat is read again from since: {floor}"
    );
}

#[tokio::test]
async fn the_cap_defers_whole_conversations_and_the_cursor_brings_them_back() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": [chat(CHAT_A, -1), chat(CHAT_B, -2)]}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    let id = chat_of(url);
                    // B's messages are newer than A's, so B is kept first.
                    let shift = if id == CHAT_B { 0 } else { -50 };
                    let messages: Vec<Value> = (0..40)
                        .map(|index| {
                            message(
                                &format!("{id}-{index}"),
                                shift - index - 5,
                                shift - index - 5,
                                "x",
                            )
                        })
                        .collect();
                    (200, json!({"value": messages}), json!({}))
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let since = since_hours(3);
    let first = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "max_messages": 50}),
        )
        .await;
    assert_eq!(first["returnedMessages"], 40);
    assert_eq!(first["truncated"], true);
    let home = &first["tenants"][0];
    assert_eq!(home["conversations"][0]["chatId"], CHAT_B);
    assert_eq!(home["deferred"][0]["chatId"], CHAT_A);
    assert_eq!(home["deferred"][0]["newMessages"], 40);

    session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "max_messages": 50,
                   "cursors": first["cursors"]}),
        )
        .await;
    let second: HashMap<String, DateTime<Utc>> = stub.batches()[1]
        .batch()
        .iter()
        .map(|(_, url)| (chat_of(url), floor_of(url)))
        .collect();
    assert!(
        second[CHAT_A] < Utc::now() - TimeDelta::hours(2),
        "the deferred chat keeps its old floor: {}",
        second[CHAT_A]
    );
    assert!(
        second[CHAT_B] > Utc::now() - TimeDelta::minutes(10),
        "the returned chat moved on: {}",
        second[CHAT_B]
    );
}

#[tokio::test]
async fn a_channel_resumes_from_the_delta_link_graph_returned() {
    let delta = format!(
        "https://graph.microsoft.com/v1.0/teams/{TEAM}/channels/{CHANNEL}/messages/delta?$deltatoken=abc"
    );
    // One message, the same instant on every answer, as Graph would repeat it.
    let repeated = message("1700", -10, -10, "<p>Agenda is up</p>");
    let stub = stub(Arc::new(move |seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": []}));
        }
        if seen.target == "/v1.0/me/joinedTeams" {
            return (
                200,
                json!({"value": [{"id": TEAM, "displayName": "Board"}]}),
            );
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    if url.starts_with(&format!("/teams/{TEAM}/channels?")) {
                        return (
                            200,
                            json!({"value": [{"id": CHANNEL, "displayName": "General"}]}),
                            json!({}),
                        );
                    }
                    (
                        200,
                        json!({"value": [repeated], "@odata.deltaLink": delta}),
                        json!({}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let session = home_session(&stub).await;
    let since = since_hours(1);
    let first = session
        .expect("teams_digest", json!({"since": since}))
        .await;
    let channel = &first["tenants"][0]["conversations"][0];
    assert_eq!(channel["kind"], "channel");
    assert_eq!(channel["teamId"], TEAM);
    assert_eq!(channel["channelId"], CHANNEL);
    assert!(channel["channelName"].as_str().unwrap().contains("General"));
    assert!(
        channel["messages"][0]["body"]
            .as_str()
            .unwrap()
            .contains("Agenda is up")
    );
    let deltas = |stub: &Stub| -> Vec<String> {
        stub.batches()
            .iter()
            .flat_map(Seen::batch)
            .map(|(_, url)| url)
            .filter(|url| url.contains("/messages/delta"))
            .collect()
    };
    let initial = deltas(&stub);
    assert_eq!(initial.len(), 1);
    assert!(
        initial[0].contains("%24filter=lastModifiedDateTime+gt+"),
        "{initial:?}"
    );

    let second = session
        .expect(
            "teams_digest",
            json!({"since": since, "cursors": first["cursors"]}),
        )
        .await;
    let resumed = deltas(&stub);
    assert_eq!(
        resumed[1],
        format!("/teams/{TEAM}/channels/{CHANNEL}/messages/delta?$deltatoken=abc")
    );
    // The stub repeats the same message; the created-after floor keeps it out.
    assert_eq!(second["returnedMessages"], 0, "{second}");
}

/// One team, one channel, `total` messages a minute apart split into pages of
/// `per_page`; a delta request without a skip token honours its floor. The
/// first `failures` channel-list requests answer 500.
fn busy_channel(total: i64, per_page: usize, failures: usize) -> Responder {
    let base = Utc::now() - TimeDelta::minutes(90);
    let failures = std::sync::atomic::AtomicUsize::new(failures);
    Arc::new(move |seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": []}));
        }
        if seen.target == "/v1.0/me/joinedTeams" {
            return (
                200,
                json!({"value": [{"id": TEAM, "displayName": "Board"}]}),
            );
        }
        let answer = |url: &str| {
            if url.starts_with(&format!("/teams/{TEAM}/channels?")) {
                use std::sync::atomic::Ordering::SeqCst;
                if failures.load(SeqCst) > 0 {
                    failures.fetch_sub(1, SeqCst);
                    return (500, json!({"error": {"message": "broken"}}), json!({}));
                }
                let channels = json!({"value": [{"id": CHANNEL, "displayName": "General"}]});
                return (200, channels, json!({}));
            }
            let page: usize = url
                .split("skiptoken=p")
                .nth(1)
                .map_or(0, |page| page.parse().unwrap());
            let floor = if page == 0 {
                floor_of(url)
            } else {
                DateTime::<Utc>::MIN_UTC
            };
            let items: Vec<Value> = (0..total)
                .map(|index| (index, base + TimeDelta::minutes(index)))
                .filter(|(_, at)| *at > floor)
                .map(|(index, at)| {
                    let mut m = message(&index.to_string(), 0, 0, &format!("message {index}"));
                    m["createdDateTime"] = json!(graph_time(at));
                    m["lastModifiedDateTime"] = json!(graph_time(at));
                    m
                })
                .collect();
            let link = format!(
                "https://graph.microsoft.com/v1.0/teams/{TEAM}/channels/{CHANNEL}/messages/delta?"
            );
            let slice: Vec<&Value> = items.iter().skip(page * per_page).take(per_page).collect();
            let mut body = json!({ "value": slice });
            if (page + 1) * per_page < items.len() {
                body["@odata.nextLink"] = json!(format!("{link}$skiptoken=p{}", page + 1));
            } else {
                body["@odata.deltaLink"] = json!(format!("{link}$deltatoken=abc"));
            }
            (200, body, json!({}))
        };
        (200, batch_answer(seen, answer))
    })
}

#[tokio::test]
async fn a_channel_too_big_for_the_cap_comes_back_oldest_first_and_the_rest_next_time() {
    let stub = stub(busy_channel(60, 60, 0)).await;
    let session = home_session(&stub).await;
    let mut arguments = json!({"since": since_hours(2), "max_messages": 50});
    let first = session.expect("teams_digest", arguments.clone()).await;
    let home = &first["tenants"][0];
    assert_eq!(home["conversations"][0]["messageCount"], 50, "{first}");
    assert_eq!(home["deferred"][0]["channelId"], CHANNEL);
    assert_eq!(home["deferred"][0]["newMessages"], 10);
    arguments["cursors"] = first["cursors"].clone();
    let second = session.expect("teams_digest", arguments).await;
    let rest = &second["tenants"][0]["conversations"][0];
    assert_eq!(rest["messageCount"], 10, "{second}");
    let body = rest["messages"][0]["body"].as_str().unwrap();
    assert!(body.contains("message 50"), "{body}");
}

#[tokio::test]
async fn a_channel_with_unread_pages_that_cannot_fit_is_an_error_with_a_remainder() {
    let stub = stub(busy_channel(80, 20, 0)).await;
    let session = home_session(&stub).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(2), "max_messages": 50}),
        )
        .await;
    let home = &out["tenants"][0];
    assert_eq!(home["deferred"], json!([]), "{out}");
    assert_eq!(
        home["errors"][0]["remainder"],
        json!({"tool": "list_channel_messages", "team_id": TEAM, "channel_id": CHANNEL})
    );
}

#[tokio::test]
async fn a_failed_channel_list_does_not_skip_that_teams_messages() {
    let stub = stub(busy_channel(1, 1, 1)).await;
    let session = home_session(&stub).await;
    let mut arguments = json!({"since": since_hours(2)});
    let first = session.expect("teams_digest", arguments.clone()).await;
    assert_eq!(first["tenants"][0]["errors"][0]["kind"], "team", "{first}");
    arguments["cursors"] = first["cursors"].clone();
    let second = session.expect("teams_digest", arguments).await;
    assert_eq!(second["returnedMessages"], 1, "{second}");
}

// ---- guest tenants -------------------------------------------------------

fn jwt(claims: &Value) -> String {
    let header = URL_SAFE_NO_PAD.encode(br#"{"alg":"RS256","typ":"JWT"}"#);
    let payload = URL_SAFE_NO_PAD.encode(claims.to_string());
    format!("{header}.{payload}.c2ln")
}

/// The `tid` of a bearer, or `home` for the harness's opaque home token.
fn tid_of(bearer: &str) -> String {
    let token = bearer.trim_start_matches("Bearer ");
    let payload = token.split('.').nth(1).unwrap_or_default();
    let claims: Value = URL_SAFE_NO_PAD
        .decode(payload)
        .ok()
        .and_then(|bytes| serde_json::from_slice(&bytes).ok())
        .unwrap_or(Value::Null);
    claims["tid"].as_str().unwrap_or("home").to_owned()
}

fn guest_service(stub: &Stub) -> (M365McpService, GuestTokens) {
    let mut cfg = Config::new(
        "https://m365-mcp.example",
        HOME_TID,
        "127.0.0.1:0".parse::<SocketAddr>().unwrap(),
    )
    .unwrap();
    cfg.client_id = Some(CLIENT.to_owned());
    cfg.entra_token_url = format!("{}/{HOME_TID}/oauth2/v2.0/token", stub.base);
    cfg.allowed_subjects = vec![JORDAN.to_owned()];
    cfg.families = Families::NONE;
    cfg.guest_tenants = parse_guest_tenants(
        &format!("fabrikam={FABRIKAM},tailspin={TAILSPIN}"),
        HOME_TID,
    )
    .unwrap();
    let guests = GuestTokens::new(&cfg).unwrap();
    let service = home_service(stub).with_guests(Some(guests.clone()));
    (service, guests)
}

#[tokio::test]
#[allow(clippy::too_many_lines)]
async fn every_tenant_is_read_with_its_own_token_and_one_that_fails_does_not_stop_the_rest() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen
            .target
            .contains(&format!("/{FABRIKAM}/oauth2/v2.0/token"))
        {
            return (
                200,
                json!({
                    "token_type": "Bearer",
                    "expires_in": 3599,
                    "access_token": jwt(&json!({"aud": "https://graph.microsoft.com",
                        "tid": FABRIKAM, "sub": "guest-sub", "appid": CLIENT})),
                    "refresh_token": "guest-rt",
                }),
            );
        }
        if seen.target.contains("/oauth2/v2.0/token") {
            return (
                400,
                json!({"error": "invalid_grant", "error_description":
                       "AADSTS65001: The user or administrator has not consented."}),
            );
        }
        let tenant = tid_of(seen.authorization.as_deref().unwrap_or_default());
        let id = if tenant == FABRIKAM { CHAT_B } else { CHAT_A };
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": [chat(id, -5)]}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |_| {
                    (
                        200,
                        json!({"value": [message(&format!("m-{tenant}"), -5, -5, "hi")]}),
                        json!({}),
                    )
                }),
            );
        }
        (404, json!({}))
    }))
    .await;
    let (service, guests) = guest_service(&stub);
    guests.seed_home(
        &subject_key("tenant", &format!("sub-{JORDAN}")),
        "home-refresh-token-0123456789",
    );
    let session = crate::teams::tests::service_session(service, Some(JORDAN)).await;
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(1), "include_channels": false}),
        )
        .await;
    let tenants = out["tenants"].as_array().unwrap();
    let names: Vec<&str> = tenants
        .iter()
        .map(|tenant| tenant["tenant"].as_str().unwrap())
        .collect();
    assert_eq!(names, vec!["home", "fabrikam", "tailspin"]);
    assert_eq!(tenants[0]["conversations"][0]["chatId"], CHAT_A);
    assert_eq!(tenants[1]["conversations"][0]["chatId"], CHAT_B);
    assert_eq!(tenants[1]["tenantId"], FABRIKAM);
    assert_eq!(tenants[2]["status"], "error");
    let error = tenants[2]["error"].as_str().unwrap();
    assert!(error.contains("tailspin"), "{error}");
    assert!(error.contains("adminconsent"), "{error}");
    assert!(out["cursors"].get("tailspin").is_none());
    assert!(
        out["cursors"]["fabrikam"]
            .as_str()
            .unwrap()
            .starts_with("nl_")
    );

    // Every Graph call carried either the home token or fabrikam's, and fabrikam's
    // went to exactly its two calls: the chat page and the batch.
    let graph = stub.graph();
    for seen in &graph {
        let tenant = tid_of(seen.authorization.as_deref().unwrap_or_default());
        assert!(tenant == FABRIKAM || tenant == "home", "{tenant}");
    }
    assert_eq!(
        graph
            .iter()
            .filter(|seen| tid_of(seen.authorization.as_deref().unwrap_or_default()) == FABRIKAM)
            .count(),
        2
    );

    // A cursor is bound to its tenant: fabrikam's handle presented for home is
    // unknown there.
    let swapped = session
        .expect(
            "teams_digest",
            json!({"since": since_hours(1), "include_channels": false, "tenants": ["home"],
                   "cursors": {"home": out["cursors"]["fabrikam"]}}),
        )
        .await;
    assert!(
        swapped["tenants"][0]["cursorStatus"]
            .as_str()
            .unwrap()
            .contains("unknown or expired")
    );

    let unknown = session
        .call(
            "teams_digest",
            json!({"since": since_hours(1), "tenants": ["nowhere"]}),
        )
        .await
        .unwrap_err();
    assert!(unknown.contains("nowhere"), "{unknown}");
}

// ---- refusals and the advertised schema ----------------------------------

#[tokio::test]
async fn an_unreadable_since_is_refused_and_graph_is_never_asked() {
    let stub = stub(Arc::new(|_: &Seen| (200, json!({"value": []})))).await;
    let session = home_session(&stub).await;
    for since in ["yesterday", "2026-13-01T00:00:00Z", ""] {
        let error = session
            .call("teams_digest", json!({"since": since}))
            .await
            .unwrap_err();
        assert!(error.contains("RFC 3339"), "{error}");
    }
    let future = (Utc::now() + TimeDelta::hours(1)).to_rfc3339();
    let error = session
        .call("teams_digest", json!({"since": future}))
        .await
        .unwrap_err();
    assert!(error.contains("future"), "{error}");
    let error = session
        .call(
            "teams_digest",
            json!({"since": since_hours(1), "tenant": "home"}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("tenant"), "{error}");
    assert!(stub.graph().is_empty());
}

#[tokio::test]
async fn the_tool_is_advertised_read_only_with_its_bounds_and_the_wrapper_sentence() {
    let session = crate::teams::tests::listing_session().await;
    let tools = session.tools().await;
    let tool = tools
        .iter()
        .find(|tool| tool["name"] == "teams_digest")
        .expect("teams_digest is advertised on every mount");
    let description = tool["description"].as_str().unwrap();
    assert!(description.contains("trust=\"external\""), "{description}");
    assert!(description.contains("`cursors`"), "{description}");
    assert_eq!(tool["annotations"]["readOnlyHint"], true);
    let max = &tool["inputSchema"]["properties"]["max_messages"];
    assert_eq!(max["minimum"], MIN_MAX_MESSAGES);
    assert_eq!(max["maximum"], MAX_MAX_MESSAGES);
    assert_eq!(max["default"], DEFAULT_MAX_MESSAGES);
    assert_eq!(tool["inputSchema"]["required"], json!(["since"]));
    assert!(tool["inputSchema"]["properties"].get("tenant").is_none());
}

#[test]
fn a_batch_never_holds_more_than_twenty_requests() {
    let requests: Vec<(String, String)> = (0..41)
        .map(|index| (index.to_string(), format!("/me/chats/{index}/messages")))
        .collect();
    let bodies = batch_bodies(&requests);
    let sizes: Vec<usize> = bodies
        .iter()
        .map(|body| body["requests"].as_array().unwrap().len())
        .collect();
    assert_eq!(sizes, vec![20, 20, 1]);
    assert_eq!(bodies[2]["requests"][0]["id"], "0");
    assert_eq!(bodies[2]["requests"][0]["url"], "/me/chats/40/messages");
    assert_eq!(bodies[0]["requests"][0]["method"], "GET");
}

// ---- the cursor arithmetic -----------------------------------------------

fn conversation(key: &str, newest: DateTime<Utc>) -> Conversation {
    Conversation {
        key: key.to_owned(),
        entry: json!({}),
        messages: vec![(Some(newest), json!({}))],
        advance: Advance::Chat(newest),
    }
}

#[test]
fn the_next_cursor_moves_past_what_was_returned_and_nothing_else() {
    let start = Utc::now();
    let prior = TenantState::fresh(start - TimeDelta::days(1));
    let returned_long_ago = start - TimeDelta::hours(3);
    let returned_in_overlap = start - TimeDelta::seconds(30);
    let fetch = TenantFetch {
        conversations: vec![
            conversation("returned", returned_long_ago),
            conversation("overlap", returned_in_overlap),
            conversation("deferred", start - TimeDelta::hours(1)),
        ],
        held_chats: vec!["failed".to_owned()],
        discovery_complete: true,
        ..TenantFetch::default()
    };
    let included: HashMap<String, usize> =
        [("returned".to_owned(), 1), ("overlap".to_owned(), 1)].into();
    let next = next_state(&prior, &fetch, &included, start, false);
    assert_eq!(next.as_of, start - TimeDelta::seconds(OVERLAP_SECS));
    assert!(!next.chats.contains_key("returned"), "covered by asOf");
    assert_eq!(next.chats["overlap"], returned_in_overlap);
    assert_eq!(next.chats["deferred"], prior.as_of, "held back");
    assert_eq!(next.chats["failed"], prior.as_of, "held back");

    // An incomplete discovery cannot move `asOf`: a chat it did not reach may
    // have news.
    let incomplete = TenantFetch::default();
    assert_eq!(
        next_state(&prior, &incomplete, &HashMap::new(), start, false).as_of,
        prior.as_of
    );

    // A floor inside the overlap survives a run that saw nothing new there.
    let quiet = TenantFetch {
        discovery_complete: true,
        ..TenantFetch::default()
    };
    let again = next_state(&next, &quiet, &HashMap::new(), start, false);
    assert_eq!(again.chats["overlap"], returned_in_overlap);
}

#[test]
fn since_stays_a_lower_bound_on_a_resumed_cursor() {
    let old = Utc::now() - TimeDelta::days(3);
    let mut state = TenantState::fresh(old);
    state.chats.insert("a".to_owned(), old);
    let since = Utc::now() - TimeDelta::hours(1);
    let raised = state.raised_to(since);
    assert_eq!(raised.as_of, since - TimeDelta::milliseconds(1));
    assert_eq!(raised.chats["a"], since - TimeDelta::milliseconds(1));
}

// ---- paging inside a chat ------------------------------------------------

/// A chat whose new messages span pages: `per_page` on each, newest first,
/// `total` in all, one minute apart starting `start_minutes` ago. The stamps
/// are fixed when the stub is built, as Graph's would be.
fn paged_chat(total: usize, per_page: usize, start_minutes: i64) -> Responder {
    let base = Utc::now() - TimeDelta::minutes(start_minutes);
    let all: Vec<Value> = (0..total)
        .map(|index| {
            let at = graph_time(base + TimeDelta::minutes(i64::try_from(index).unwrap()));
            let mut m = message(&format!("m{index:03}"), 0, 0, &format!("message {index}"));
            m["createdDateTime"] = json!(at);
            m["lastModifiedDateTime"] = json!(at);
            m
        })
        .rev()
        .collect();
    Arc::new(move |seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": [chat(CHAT_A, 30)]}));
        }
        if seen.target == "/v1.0/$batch" {
            return (
                200,
                batch_answer(seen, |url| {
                    let page: usize = url
                        .split("%24skiptoken=p")
                        .nth(1)
                        .or_else(|| url.split("$skiptoken=p").nth(1))
                        .and_then(|rest| rest.split('&').next())
                        .and_then(|page| page.parse().ok())
                        .unwrap_or(0);
                    let items: Vec<Value> = all
                        .iter()
                        .skip(page * per_page)
                        .take(per_page)
                        .cloned()
                        .collect();
                    let mut body = json!({"value": items});
                    if (page + 1) * per_page < all.len() {
                        // The documented continuation drops the `/me` alias.
                        body["@odata.nextLink"] = json!(format!(
                            "https://graph.microsoft.com/v1.0/chats/{CHAT_A}/messages?$skiptoken=p{}",
                            page + 1
                        ));
                    }
                    (200, body, json!({}))
                }),
            );
        }
        (404, json!({}))
    })
}

#[tokio::test]
async fn a_chat_with_two_pages_inside_the_window_comes_back_whole() {
    let stub = stub(paged_chat(7, 4, 30)).await;
    let session = home_session(&stub).await;
    let since = since_hours(2);
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false}),
        )
        .await;
    let chat = &out["tenants"][0]["conversations"][0];
    assert_eq!(chat["messageCount"], 7, "{out}");
    assert_eq!(chat["pagesRead"], 2);
    assert!(
        chat.get("more").is_none() && chat.get("partial").is_none(),
        "{chat}"
    );
    let first = chat["messages"][0]["body"].as_str().unwrap();
    assert!(first.contains("message 0"), "oldest first: {first}");
    let batches = stub.batches();
    assert_eq!(batches.len(), 2, "page two rides in a second batch round");
    assert_eq!(
        batches[1].batch()[0].1,
        format!("/chats/{CHAT_A}/messages?$skiptoken=p1")
    );
    assert_eq!(out["tenants"][0]["errors"], json!([]));

    // Nothing is repeated on resume.
    let again = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "cursors": out["cursors"]}),
        )
        .await;
    assert_eq!(again["returnedMessages"], 0, "{again}");
}

#[tokio::test]
async fn a_chat_too_big_for_the_cap_comes_back_oldest_first_and_the_rest_next_time() {
    let stub = stub(paged_chat(60, 25, 90)).await;
    let session = home_session(&stub).await;
    let since = since_hours(2);
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "max_messages": 50}),
        )
        .await;
    let home = &out["tenants"][0];
    let chat = &home["conversations"][0];
    assert_eq!(chat["messageCount"], 50, "{out}");
    assert_eq!(chat["partial"], true);
    assert_eq!(chat["notYetReturned"], 10);
    assert!(
        chat["messages"][0]["body"]
            .as_str()
            .unwrap()
            .contains("message 0")
    );
    assert!(
        chat["messages"][49]["body"]
            .as_str()
            .unwrap()
            .contains("message 49")
    );
    assert_eq!(home["deferred"][0]["newMessages"], 10);
    assert_eq!(out["truncated"], true);

    let next = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "max_messages": 50,
                   "cursors": out["cursors"]}),
        )
        .await;
    let chat = &next["tenants"][0]["conversations"][0];
    assert_eq!(chat["messageCount"], 10, "{next}");
    assert!(
        chat["messages"][0]["body"]
            .as_str()
            .unwrap()
            .contains("message 50")
    );
    assert!(chat.get("partial").is_none());
}

#[tokio::test]
async fn a_chat_past_the_page_limit_is_held_and_says_so() {
    let stub = stub(paged_chat(30, 1, 60)).await;
    let session = home_session(&stub).await;
    let since = since_hours(2);
    let out = session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false}),
        )
        .await;
    let home = &out["tenants"][0];
    assert_eq!(home["conversations"], json!([]), "{out}");
    assert_eq!(home["errors"][0]["chatId"], CHAT_A);
    assert_eq!(home["errors"][0]["remainder"]["tool"], "list_chat_messages");
    assert_eq!(stub.batches().len(), MAX_PAGES_PER_CHAT);

    session
        .expect(
            "teams_digest",
            json!({"since": since, "include_channels": false, "cursors": out["cursors"]}),
        )
        .await;
    let batches = stub.batches();
    let floor = floor_of(&batches[MAX_PAGES_PER_CHAT].batch()[0].1);
    assert!(
        floor < Utc::now() - TimeDelta::minutes(110),
        "the held chat is read again from since: {floor}"
    );
}

/// One call reads 100 channels of a tenant; the next one starts with those it
/// left out, and only then is the answer whole.
#[tokio::test]
async fn channels_over_the_cap_are_said_and_read_by_the_next_call() {
    let stub = stub(Arc::new(|seen: &Seen| {
        if seen.target.starts_with("/v1.0/me/chats?") {
            return (200, json!({"value": []}));
        }
        if seen.target == "/v1.0/me/joinedTeams" {
            return (
                200,
                json!({"value": [{"id": TEAM, "displayName": "Board"}]}),
            );
        }
        let answer = |url: &str| {
            if url.starts_with(&format!("/teams/{TEAM}/channels?")) {
                let channels: Vec<Value> = (0..120)
                    .map(|n| json!({"id": format!("19:c{n:03}@thread.tacv2"), "displayName": "C"}))
                    .collect();
                return (200, json!({ "value": channels }), json!({}));
            }
            let items = if url.contains("19:c119@") {
                json!([message("1", -10, -10, "<p>In the last channel</p>")])
            } else {
                json!([])
            };
            let path = url.split('?').next().unwrap();
            let delta = format!("https://graph.microsoft.com/v1.0{path}?$deltatoken=abc");
            (
                200,
                json!({"value": items, "@odata.deltaLink": delta}),
                json!({}),
            )
        };
        (200, batch_answer(seen, answer))
    }))
    .await;
    let session = home_session(&stub).await;
    let mut arguments = json!({"since": since_hours(1)});
    let first = session.expect("teams_digest", arguments.clone()).await;
    assert_eq!(first["returnedMessages"], 0);
    assert_eq!(first["truncated"], true, "{first}");
    assert_eq!(first["tenants"][0]["coverage"]["channelsNotScanned"], 20);
    assert!(first["note"].as_str().unwrap().contains("20 channels"));

    arguments["cursors"] = first["cursors"].clone();
    let second = session.expect("teams_digest", arguments).await;
    assert_eq!(second["returnedMessages"], 1, "{second}");
    assert_eq!(second["truncated"], false, "every channel was just read");
}
