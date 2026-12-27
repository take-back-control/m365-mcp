//! Acceptance tests for replaced drafts, through the MCP transport against a
//! fake mailbox that behaves like Exchange where it matters here:
//!
//! * **Ids.** Every message has an immutable id (`imm-N`) and a regular id
//!   that names its folder (`reg-N-drafts`); a regular id stops resolving
//!   when the message moves, an immutable one does not. Graph answers with
//!   the immutable form only when the request asked with
//!   `Prefer: IdType="ImmutableId"`.
//! * **Saves.** A web edit changes the draft in place (same id, marker
//!   kept). Apple Mail and desktop Outlook delete the draft and create a new
//!   one: new id, new `createdDateTime`, no marker; Apple Mail in a new
//!   conversation and as `ApplePlainTextBody`, Outlook in the same one.
//! * **Writes** honour `If-Match` against the changeKey.

#![allow(
    clippy::unwrap_used,
    clippy::expect_used,
    clippy::panic,
    clippy::useless_let_if_seq
)]

use std::sync::{Arc, Mutex};

use axum::Router;
use axum::http::{HeaderMap, Method, StatusCode, Uri, header};
use chrono::{Duration, SecondsFormat, Utc};
use serde_json::{Value, json};

use crate::config::Delegate;
use crate::teams::tests::{Session, session_for};

const JORDAN: &str = "jordan.example@example.net";
const LENA: &str = "lena.example@example.net";
const PREFIX: &str = "/v1.0/users/jordan.example@example.net";

const QUOTE: &str = "<div id=\"appendonsend\"></div>\r\n<hr style=\"display:inline-block;\
    width:98%\" tabindex=\"-1\">\r\n<div id=\"divRplyFwdMsg\" dir=\"ltr\"><b>From:</b> Sam\
    </div>\r\n<div>Here is the lane 2 proposal for exploration.</div>\r\n</body>\r\n</html>";

type Reply = (StatusCode, [(header::HeaderName, &'static str); 1], String);

fn stamp(offset_secs: i64) -> String {
    (Utc::now() + Duration::seconds(offset_secs)).to_rfc3339_opts(SecondsFormat::Secs, true)
}

fn to(addresses: &[&str]) -> Value {
    Value::Array(
        addresses
            .iter()
            .map(|address| json!({"emailAddress": {"address": address}}))
            .collect(),
    )
}

#[derive(Debug, Clone)]
struct Item {
    number: usize,
    folder: String,
    message: Value,
}

#[derive(Debug, Default)]
struct Mailbox {
    items: Vec<Item>,
    next: usize,
    change: usize,
    /// Every request: method, target, and its `Prefer` header.
    seen: Vec<(String, String, Option<String>)>,
}

impl Mailbox {
    fn insert(&mut self, folder: &str, mut message: Value) -> String {
        self.next += 1;
        self.change += 1;
        let number = self.next;
        message["changeKey"] = json!(format!("ck{}", self.change));
        if message.get("createdDateTime").is_none() {
            message["createdDateTime"] = json!(stamp(0));
        }
        if message.get("lastModifiedDateTime").is_none() {
            message["lastModifiedDateTime"] = message["createdDateTime"].clone();
        }
        self.items.push(Item {
            number,
            folder: folder.to_owned(),
            message,
        });
        format!("imm-{number}")
    }

    fn resolve(&self, id: &str) -> Option<usize> {
        self.items.iter().position(|item| {
            id == format!("imm-{}", item.number)
                || id == format!("reg-{}-{}", item.number, item.folder)
        })
    }

    fn view(&self, index: usize, immutable: bool) -> Value {
        let item = &self.items[index];
        let mut message = item.message.clone();
        message["id"] = json!(if immutable {
            format!("imm-{}", item.number)
        } else {
            format!("reg-{}-{}", item.number, item.folder)
        });
        message["parentFolderId"] = json!(item.folder);
        message
    }

    fn bump(&mut self, index: usize) {
        self.change += 1;
        self.items[index].message["changeKey"] = json!(format!("ck{}", self.change));
    }
}

struct Fake(Arc<Mutex<Mailbox>>);

impl Fake {
    fn with<T>(&self, change: impl FnOnce(&mut Mailbox) -> T) -> T {
        change(&mut self.0.lock().unwrap())
    }

    /// Apple Mail saving the principal's edit: the old draft deleted, a new one in
    /// a new conversation with no marker and a plain-text-styled body.
    fn apple_mail_save(&self, id: &str, text: &str) -> String {
        self.with(|mailbox| {
            let index = mailbox.resolve(id).unwrap();
            let old = mailbox.items.remove(index).message;
            mailbox.insert(
                "drafts",
                json!({
                    "isDraft": true,
                    "subject": old["subject"],
                    "toRecipients": old["toRecipients"],
                    "ccRecipients": old["ccRecipients"],
                    "conversationId": "conv-apple",
                    "createdDateTime": stamp(150),
                    "body": {"contentType": "html", "content": format!(
                        "<html><body><div class=\"ApplePlainTextBody\">{text}</div></body></html>")},
                }),
            )
        })
    }

    /// Desktop Outlook saving the principal's edit: delete and create, the same
    /// conversation, the principal's line above the agent's text, the quote kept.
    fn outlook_save(&self, id: &str, jordans_line: &str) -> String {
        self.with(|mailbox| {
            let index = mailbox.resolve(id).unwrap();
            let old = mailbox.items.remove(index).message;
            let body = old["body"]["content"].as_str().unwrap().replacen(
                "<body dir=\"ltr\">",
                &format!("<body dir=\"ltr\"><div>{jordans_line}</div>"),
                1,
            );
            mailbox.insert(
                "drafts",
                json!({
                    "isDraft": true,
                    "subject": old["subject"],
                    "toRecipients": old["toRecipients"],
                    "ccRecipients": old["ccRecipients"],
                    "conversationId": old["conversationId"],
                    "createdDateTime": stamp(120),
                    "body": {"contentType": "html", "content": body},
                }),
            )
        })
    }

    /// Outlook on the web: the draft changed in place, marker kept.
    fn web_edit(&self, id: &str, text: &str) {
        self.with(|mailbox| {
            let index = mailbox.resolve(id).unwrap();
            mailbox.items[index].message["body"]["content"] =
                json!(format!("<html><body><div>{text}</div></body></html>"));
            mailbox.items[index].message["lastModifiedDateTime"] = json!(stamp(300));
            mailbox.bump(index);
        });
    }

    fn move_to(&self, id: &str, folder: &str) {
        self.with(|mailbox| {
            let index = mailbox.resolve(id).unwrap();
            mailbox.items[index].folder = folder.to_owned();
        });
    }

    fn body_of(&self, id: &str) -> String {
        self.with(|mailbox| {
            let index = mailbox.resolve(id).unwrap();
            mailbox.items[index].message["body"]["content"]
                .as_str()
                .unwrap()
                .to_owned()
        })
    }

    fn preferences(&self) -> Vec<(String, Option<String>)> {
        self.with(|mailbox| {
            mailbox
                .seen
                .iter()
                .map(|(_, target, prefer)| (target.clone(), prefer.clone()))
                .collect()
        })
    }
}

fn answer(status: StatusCode, body: &Value) -> Reply {
    (
        status,
        [(header::CONTENT_TYPE, "application/json")],
        if body.is_null() {
            String::new()
        } else {
            body.to_string()
        },
    )
}

fn not_found() -> Reply {
    answer(
        StatusCode::NOT_FOUND,
        &json!({"error": {"code": "ErrorItemNotFound",
                          "message": "The specified object was not found in the store."}}),
    )
}

#[allow(clippy::too_many_lines)]
fn handle(
    mailbox: &mut Mailbox,
    method: &Method,
    uri: &Uri,
    headers: &HeaderMap,
    body: &[u8],
) -> Reply {
    let prefer = headers
        .get("prefer")
        .and_then(|value| value.to_str().ok())
        .map(str::to_owned);
    mailbox
        .seen
        .push((method.to_string(), uri.to_string(), prefer.clone()));
    let immutable = prefer.is_some_and(|prefer| prefer.contains("IdType=\"ImmutableId\""));
    let path =
        percent_encoding::percent_decode_str(uri.path().strip_prefix(PREFIX).unwrap_or_default())
            .decode_utf8_lossy()
            .into_owned();
    let segments: Vec<&str> = path.trim_start_matches('/').split('/').collect();
    let request: Value = serde_json::from_slice(body).unwrap_or(Value::Null);
    match (method.as_str(), segments.as_slice()) {
        ("GET", ["mailFolders", "drafts", "messages"]) => {
            let mut indices: Vec<usize> = (0..mailbox.items.len())
                .filter(|index| mailbox.items[*index].folder == "drafts")
                .collect();
            indices.sort_by_key(|index| {
                std::cmp::Reverse(
                    mailbox.items[*index].message["lastModifiedDateTime"]
                        .as_str()
                        .unwrap_or_default()
                        .to_owned(),
                )
            });
            let value: Vec<Value> = indices
                .into_iter()
                .map(|index| mailbox.view(index, immutable))
                .collect();
            answer(StatusCode::OK, &json!({ "value": value }))
        }
        ("GET", ["mailFolders", "deleteditems"]) => {
            answer(StatusCode::OK, &json!({"id": "deleteditems"}))
        }
        ("GET", ["messages", id]) => mailbox.resolve(id).map_or_else(not_found, |index| {
            answer(StatusCode::OK, &mailbox.view(index, immutable))
        }),
        ("POST", ["messages"]) => {
            let mut message = request;
            message["isDraft"] = json!(true);
            message["conversationId"] = json!(format!("conv-{}", mailbox.next + 1));
            let id = mailbox.insert("drafts", message);
            let index = mailbox.resolve(&id).unwrap();
            answer(StatusCode::CREATED, &mailbox.view(index, immutable))
        }
        ("POST", ["messages", id, action @ ("createReply" | "createReplyAll")]) => {
            let Some(index) = mailbox.resolve(id) else {
                return not_found();
            };
            let original = mailbox.items[index].message.clone();
            let mut recipients = vec![original["from"].clone()];
            let mut cc = Vec::new();
            if *action == "createReplyAll" {
                recipients.extend(
                    original["toRecipients"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .filter(|recipient| recipient["emailAddress"]["address"] != json!(JORDAN))
                        .cloned(),
                );
                cc = original["ccRecipients"]
                    .as_array()
                    .cloned()
                    .unwrap_or_default();
            }
            let id = mailbox.insert(
                "drafts",
                json!({
                    "isDraft": true,
                    "subject": format!("RE: {}", original["subject"].as_str().unwrap()),
                    "toRecipients": recipients,
                    "ccRecipients": cc,
                    "conversationId": original["conversationId"],
                    "body": {"contentType": "html", "content":
                        format!("<html><head></head><body dir=\"ltr\">\r\n{QUOTE}")},
                }),
            );
            let index = mailbox.resolve(&id).unwrap();
            answer(StatusCode::CREATED, &mailbox.view(index, immutable))
        }
        ("PATCH", ["messages", id]) => {
            let Some(index) = mailbox.resolve(id) else {
                return not_found();
            };
            let expected = format!(
                "W/\"{}\"",
                mailbox.items[index].message["changeKey"].as_str().unwrap()
            );
            if let Some(tag) = headers
                .get("if-match")
                .and_then(|value| value.to_str().ok())
                && tag != expected
            {
                return answer(
                    StatusCode::PRECONDITION_FAILED,
                    &json!({"error": {"code": "ErrorIrresolvableConflict", "message": "changed"}}),
                );
            }
            for (key, value) in request.as_object().unwrap() {
                mailbox.items[index].message[key] = value.clone();
            }
            mailbox.items[index].message["lastModifiedDateTime"] = json!(stamp(0));
            mailbox.bump(index);
            answer(StatusCode::OK, &mailbox.view(index, immutable))
        }
        ("DELETE", ["messages", id]) => {
            let Some(index) = mailbox.resolve(id) else {
                return not_found();
            };
            mailbox.items.remove(index);
            answer(StatusCode::NO_CONTENT, &Value::Null)
        }
        _ => answer(
            StatusCode::BAD_REQUEST,
            &json!({"error": {"code": "BadRequest", "message": format!("fake: {method} {path}")}}),
        ),
    }
}

async fn mailbox() -> (Fake, Session) {
    let state = Arc::new(Mutex::new(Mailbox::default()));
    let shared = state.clone();
    let app = Router::new().fallback(
        move |method: Method, uri: Uri, headers: HeaderMap, body: axum::body::Bytes| {
            let shared = shared.clone();
            async move { handle(&mut shared.lock().unwrap(), &method, &uri, &headers, &body) }
        },
    );
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let addr = listener.local_addr().unwrap();
    tokio::spawn(async move {
        let _ = axum::serve(listener, app).await;
    });
    let lena = vec![LENA.to_owned()];
    let delegate = Delegate::new(JORDAN, &lena, &lena).unwrap();
    let session = session_for(format!("http://{addr}/v1.0"), Some(delegate), Some(LENA)).await;
    (Fake(state), session)
}

fn listed<'a>(list: &'a Value, id: &str) -> &'a Value {
    list["items"]
        .as_array()
        .unwrap()
        .iter()
        .find(|item| item["id"] == json!(id))
        .unwrap_or_else(|| panic!("{id} not listed: {list}"))
}

const INTRO_TEXT: &str = "Dear Sam, let me introduce you to Nat Okafor, who runs the lane two \
                          pilot in Springfield and would value your view on the proposal.";

/// **a) Apple Mail.** the delegate writes and updates the introduction; the principal edits
/// it in Apple Mail, which replaces it; `list_drafts` names the replacement,
/// `adopt_draft` marks it, and `update_draft` changes it with the principal's edit kept.
#[tokio::test]
async fn an_apple_mail_replacement_is_found_adopted_and_updated_keeping_jordans_edit() {
    let (graph, session) = mailbox().await;
    let created = session
        .expect(
            "create_draft",
            json!({"subject": "Introducing Sam Morgan", "to": ["sam.morgan@example.com"],
                   "body": "Dear Sam, a first version."}),
        )
        .await;
    let old = created["id"].as_str().unwrap().to_owned();
    assert!(old.starts_with("imm-"), "immutable id handed out: {old}");
    let updated = session
        .expect(
            "update_draft",
            json!({"draft_id": old, "expected_change_key": created["changeKey"],
                   "body": INTRO_TEXT, "body_type": "text"}),
        )
        .await;
    assert_eq!(updated["id"], json!(old));

    let jordans = "Jordan: Sam, we met in Hamburg last spring.";
    let new = graph.apple_mail_save(&old, &format!("{jordans} {INTRO_TEXT}"));

    let list = session.expect("list_drafts", json!({})).await;
    let item = listed(&list, &new);
    assert_eq!(item["successorOf"], json!(old), "{item}");
    assert!(item["agentDraft"].is_null());

    let read = session.expect("get_draft", json!({"draft_id": new})).await;
    assert_eq!(read["successorOf"], json!(old));
    assert!(
        read["lastAgentText"]
            .as_str()
            .unwrap()
            .contains("view on the proposal"),
        "{read}"
    );
    assert!(read["replyText"].as_str().unwrap().contains("Hamburg"));

    let adopted = session
        .expect(
            "adopt_draft",
            json!({"draft_id": new, "predecessor_id": old}),
        )
        .await;
    assert_eq!(adopted["id"], json!(new));
    assert_eq!(adopted["agentDraft"]["by"], json!(LENA));
    assert_eq!(
        adopted["editedAfterAgentWrite"],
        json!(false),
        "counts from adoption"
    );
    assert_eq!(adopted["adoptedFrom"], json!(old));
    assert!(
        graph.body_of(&new).contains("Hamburg"),
        "adoption changed nothing"
    );

    let merged = format!("{jordans} {INTRO_TEXT} Lena: I have copied Nat.");
    let written = session
        .expect(
            "update_draft",
            json!({"draft_id": new, "expected_change_key": adopted["changeKey"],
                   "body": merged, "body_type": "text"}),
        )
        .await;
    assert_eq!(written["agentDraft"]["by"], json!(LENA));
    let body = graph.body_of(&new);
    assert!(body.contains("Hamburg"), "Jordan's edit stays: {body}");
    assert!(body.contains("copied Nat"), "{body}");

    let after = session.expect("get_draft", json!({"draft_id": new})).await;
    assert_eq!(after["adoptedFrom"], json!(old));
    assert!(after["successorOf"].is_null());
}

/// **b) Desktop Outlook**, a reply-all: replaced in the same
/// conversation, found, adopted, updated with the quote kept. And an
/// in-place web edit keeps the marker and says it was edited.
#[tokio::test]
async fn a_desktop_outlook_replacement_is_adopted_and_a_web_edit_keeps_the_marker() {
    let (graph, session) = mailbox().await;
    let original = graph.with(|mailbox| {
        mailbox.insert(
            "inbox",
            json!({
                "isDraft": false,
                "subject": "FST Lane 2 – TSO Use Case Proposal for Exploration",
                "from": {"emailAddress": {"address": "sudha@example.com"}},
                "toRecipients": to(&[JORDAN, "nat@example.com"]),
                "ccRecipients": to(&["clark@example.com"]),
                "conversationId": "conv-fst",
            }),
        )
    });
    let created = session
        .expect(
            "create_reply_all_draft",
            json!({"message_id": original,
                   "body": "<p>Thanks Sam, lane 2 looks right for a first exploration.</p>"}),
        )
        .await;
    let old = created["id"].as_str().unwrap().to_owned();
    let new = graph.outlook_save(&old, "Jordan: please add the cost estimate.");

    let list = session.expect("list_drafts", json!({})).await;
    assert_eq!(listed(&list, &new)["successorOf"], json!(old));
    let adopted = session
        .expect(
            "adopt_draft",
            json!({"draft_id": new, "predecessor_id": old}),
        )
        .await;
    let read = session.expect("get_draft", json!({"draft_id": new})).await;
    let reply = read["replyHtml"].as_str().unwrap().to_owned();
    assert!(reply.contains("cost estimate"), "{reply}");
    session
        .expect(
            "update_draft",
            json!({"draft_id": new, "expected_change_key": adopted["changeKey"],
                   "body": format!("{reply}<div>Lena: estimate attached.</div>")}),
        )
        .await;
    let body = graph.body_of(&new);
    assert!(
        body.contains("cost estimate"),
        "Jordan's edit stays: {body}"
    );
    assert!(body.contains("estimate attached"), "{body}");
    assert!(body.contains("divRplyFwdMsg"), "quote kept: {body}");

    // In place, in Outlook on the web: same id, marker kept, edited.
    let web = session
        .expect(
            "create_draft",
            json!({"subject": "Budget", "to": ["nat@example.com"], "body": "Draft budget."}),
        )
        .await;
    let web_id = web["id"].as_str().unwrap().to_owned();
    graph.web_edit(&web_id, "Draft budget, with Jordan's numbers.");
    let list = session.expect("list_drafts", json!({})).await;
    let item = listed(&list, &web_id);
    assert_eq!(item["agentDraft"]["by"], json!(LENA), "{item}");
    assert_eq!(item["editedAfterAgentWrite"], json!(true), "{item}");
    assert!(item["successorOf"].is_null(), "{item}");
}

/// **c) the principal starts his own draft** with the same subject and recipient
/// while the agent's draft still exists: no successorOf, adoption refused.
#[tokio::test]
async fn jordans_own_draft_beside_a_live_agent_draft_is_never_adopted() {
    let (graph, session) = mailbox().await;
    let agent = session
        .expect(
            "create_draft",
            json!({"subject": "Introducing Sam Morgan", "to": ["sam.morgan@example.com"],
                   "body": INTRO_TEXT}),
        )
        .await;
    let agent_id = agent["id"].as_str().unwrap().to_owned();
    let jordans = graph.with(|mailbox| {
        mailbox.insert(
            "drafts",
            json!({
                "isDraft": true,
                "subject": "RE: Introducing Sam Morgan",
                "toRecipients": to(&["sam.morgan@example.com"]),
                "conversationId": "conv-jordan",
                "createdDateTime": stamp(60),
                "body": {"contentType": "html", "content": format!("<div>{INTRO_TEXT}</div>")},
            }),
        )
    });
    let list = session.expect("list_drafts", json!({})).await;
    let item = listed(&list, &jordans);
    assert!(
        item.get("successorOf").is_some(),
        "the field is always there: {item}"
    );
    assert!(item["successorOf"].is_null(), "{item}");
    let read = session
        .expect("get_draft", json!({"draft_id": jordans}))
        .await;
    assert!(read["successorOf"].is_null(), "{read}");

    let before = graph.body_of(&jordans);
    let error = session
        .call(
            "adopt_draft",
            json!({"draft_id": jordans, "predecessor_id": agent_id}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("still exists"), "{error}");
    let error = session
        .call(
            "adopt_draft",
            json!({"draft_id": jordans, "predecessor_id": "imm-999"}),
        )
        .await
        .unwrap_err();
    assert!(
        error.contains("not a draft the draft tools wrote"),
        "{error}"
    );
    assert_eq!(graph.body_of(&jordans), before);
    let patched = graph.with(|mailbox| {
        mailbox
            .seen
            .iter()
            .any(|(method, target, _)| method == "PATCH" && target.contains(&jordans))
    });
    assert!(!patched, "nothing was written to Jordan's draft");
}

/// Changing only a recipient keeps the owner's edit in the draft, and what the
/// agent last wrote on record.
#[tokio::test]
async fn an_update_without_a_body_keeps_the_text_and_the_recorded_one() {
    let (graph, session) = mailbox().await;
    let created = session
        .expect(
            "create_draft",
            json!({"subject": "Numbers", "to": ["aiko.tan@kanjo.sg"], "body": "Agent text."}),
        )
        .await;
    let id = created["id"].as_str().unwrap().to_owned();
    graph.web_edit(&id, "Jordan's text.");
    let read = session.expect("get_draft", json!({"draft_id": id})).await;
    session
        .expect(
            "update_draft",
            json!({"draft_id": id, "expected_change_key": read["changeKey"],
                   "to": ["petra.klein@kanjo.sg"]}),
        )
        .await;
    let after = session.expect("get_draft", json!({"draft_id": id})).await;
    assert_eq!(after["to"], json!(["petra.klein@kanjo.sg"]));
    assert_eq!(after["replyText"], read["replyText"]);
    assert_eq!(after["lastAgentText"], json!("Agent text."));
}

/// **d) Archived, not replaced.** An agent draft moved to Archive keeps its
/// immutable id, so it still reads and updates, and a same-subject draft in
/// Drafts is not called its successor.
#[tokio::test]
async fn a_draft_moved_to_archive_keeps_its_id_and_has_no_successor() {
    let (graph, session) = mailbox().await;
    let created = session
        .expect(
            "create_draft",
            json!({"subject": "Introducing Sam Morgan", "to": ["sam.morgan@example.com"],
                   "body": INTRO_TEXT}),
        )
        .await;
    let id = created["id"].as_str().unwrap().to_owned();
    graph.move_to(&id, "archive");
    let read = session.expect("get_draft", json!({"draft_id": id})).await;
    assert_eq!(read["agentDraft"]["by"], json!(LENA));
    session
        .expect(
            "update_draft",
            json!({"draft_id": id, "expected_change_key": read["changeKey"],
                   "body": "Archived but still mine.", "body_type": "text"}),
        )
        .await;
    assert!(graph.body_of(&id).contains("still mine"));

    let jordans = graph.with(|mailbox| {
        mailbox.insert(
            "drafts",
            json!({
                "isDraft": true,
                "subject": "Introducing Sam Morgan",
                "toRecipients": to(&["sam.morgan@example.com"]),
                "createdDateTime": stamp(60),
                "body": {"contentType": "html", "content": "<div>Mine</div>"},
            }),
        )
    });
    let list = session.expect("list_drafts", json!({})).await;
    assert!(listed(&list, &jordans)["successorOf"].is_null(), "{list}");

    for (target, prefer) in graph.preferences() {
        assert!(
            prefer
                .as_deref()
                .is_some_and(|prefer| prefer.contains("IdType=\"ImmutableId\"")),
            "{target} asked without the immutable-id preference"
        );
    }
}

/// **e) A write to the replaced draft** says what happened and names the
/// successor, for `update_draft`, `get_draft` and `delete_draft` alike; a 404 on a
/// draft the tools never wrote stays Graph's own error.
#[tokio::test]
async fn a_write_to_a_replaced_draft_names_its_successor() {
    let (graph, session) = mailbox().await;
    let created = session
        .expect(
            "create_draft",
            json!({"subject": "Introducing Sam Morgan", "to": ["sam.morgan@example.com"],
                   "body": INTRO_TEXT}),
        )
        .await;
    let old = created["id"].as_str().unwrap().to_owned();
    let new = graph.apple_mail_save(&old, INTRO_TEXT);
    let expected =
        format!("draft no longer exists, probably replaced by the mail client; successor: {new}");
    for (tool, arguments) in [
        (
            "update_draft",
            json!({"draft_id": old, "expected_change_key": created["changeKey"], "body": "x"}),
        ),
        ("get_draft", json!({"draft_id": old})),
        (
            "delete_draft",
            json!({"draft_id": old, "expected_change_key": created["changeKey"]}),
        ),
    ] {
        let error = session.call(tool, arguments).await.unwrap_err();
        assert!(error.contains(&expected), "{tool}: {error}");
        assert!(error.contains("adopt_draft"), "{tool}: {error}");
    }

    // Gone with no successor in Drafts.
    graph.with(|mailbox| mailbox.items.clear());
    let error = session
        .call(
            "update_draft",
            json!({"draft_id": old, "expected_change_key": "ck1", "body": "x"}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("successor: none"), "{error}");

    let error = session
        .call("get_draft", json!({"draft_id": "imm-404"}))
        .await
        .unwrap_err();
    assert!(!error.contains("no longer exists"), "{error}");
}

/// Outlook mail paths ask for immutable ids; Teams messages and everything
/// else do not.
#[test]
fn only_outlook_mail_paths_ask_for_immutable_ids() {
    use crate::graph::wants_immutable_ids;
    for path in [
        "/me/messages/AAMk",
        "/users/jordan.example@example.net/mailFolders/drafts/messages?$top=20",
        "/me/mailFolders/inbox/messages/delta",
        "/me/messages/AAMk/createReplyAll",
        "/users/jordan.example@example.net/sendMail",
    ] {
        assert!(wants_immutable_ids(path), "{path}");
    }
    for path in [
        "/chats/19:abc@thread.v2/messages",
        "/me/chats/19:abc@thread.v2/messages",
        "/teams/t1/channels/c1/messages",
        "/me/calendar/events",
        "/me/drive/root/children?$filter=name eq 'messages'",
    ] {
        assert!(!wants_immutable_ids(path), "{path}");
    }
}
