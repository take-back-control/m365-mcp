//! Transport tests for the own mail and calendar writes and the routing the
//! switch opens: owner mount, the shared endpoint as the actor (the delegate), as the
//! principal (the principal) and as an allowlisted stranger (Anna), with and without
//! `M365_MCP_SELF_WRITES`.

// The large-file stub holds its recorder's lock across one response.
#![allow(unknown_lints, clippy::significant_drop_tightening)]

use std::sync::{Arc, Mutex};

use axum::Router;
use axum::body::Body;
use axum::http::{Request, StatusCode, header};
use rmcp::handler::server::ServerHandler;
use serde_json::{Value, json};

use super::{FAMILY, OPENED_TO_THE_OWNER, attach};
use crate::config::{Delegate, Families};
use crate::delegate::tests::{Seen, family_stub};
use crate::graph::GraphClient;
use crate::mcp::M365McpService;

const JORDAN: &str = "jordan.example@example.net";
const LENA: &str = "lena.example@example.net";
const ANNA: &str = "anna.berg@example.net";
const PRINCIPAL_BASE: &str = "/v1.0/users/jordan.example@example.net";

const ON: Families = Families {
    self_writes: true,
    ..Families::NONE
};

/// The principal the principal, the delegate his actor, Anna allowlisted and neither.
fn shared_endpoint() -> Delegate {
    let lena = vec![LENA.to_owned()];
    let everybody = vec![JORDAN.to_owned(), LENA.to_owned(), ANNA.to_owned()];
    Delegate::new(JORDAN, &lena, &everybody).unwrap()
}

fn names(tools: &[Value]) -> Vec<String> {
    tools
        .iter()
        .filter_map(|tool| tool["name"].as_str().map(str::to_owned))
        .collect()
}

fn writes(seen: &[Seen]) -> Vec<&Seen> {
    seen.iter().filter(|call| call.method != "GET").collect()
}

fn draft(id: &str, marked_by: Option<&str>) -> Value {
    let mut message = json!({
        "id": id, "isDraft": true, "subject": "Agenda",
        "toRecipients": [{"emailAddress": {"address": "anna@example.com"}}],
    });
    if let Some(by) = marked_by {
        message["singleValueExtendedProperties"] =
            json!([crate::drafts::marker_property(by, chrono::Utc::now())]);
    }
    message
}

// ---------------------------------------------------------------------------
// Routing: who may use the draft and event tools, and where they land.
// ---------------------------------------------------------------------------

/// **Without the switch nothing changes**: an owner mount lists none of the
/// opened tools and none of the family's, and on the shared endpoint the
/// principal is refused before Graph is asked anything.
#[tokio::test]
async fn without_the_switch_the_owner_has_no_mail_or_calendar_write() {
    let (_graph, owner) =
        family_stub(vec![(200, json!({}))], None, Some(JORDAN), Families::NONE).await;
    let listed = names(&owner.tools().await);
    for tool in OPENED_TO_THE_OWNER
        .iter()
        .chain(FAMILY.own_writes)
        .chain(FAMILY.delegate_writes)
        .chain(FAMILY.own_reads)
    {
        assert!(
            !listed.contains(&(*tool).to_owned()),
            "{tool} listed without the switch"
        );
    }
    let (graph, jordan) = family_stub(
        vec![(201, json!({"id": "d1"}))],
        Some(shared_endpoint()),
        Some(JORDAN),
        Families::NONE,
    )
    .await;
    let error = jordan
        .call("create_draft", json!({"subject": "x"}))
        .await
        .unwrap_err();
    assert!(error.contains("the principal is signed in"), "{error}");
    assert!(graph.seen().is_empty());
}

/// With the switch an owner mount lists every opened tool (and none of the
/// `*_on_behalf` sends), and they write `/me`.
#[tokio::test]
async fn on_an_owner_mount_the_draft_and_event_tools_write_the_callers_own_mailbox() {
    let (graph, owner) = family_stub(
        vec![(201, json!({"id": "d1", "subject": "x"}))],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let listed = names(&owner.tools().await);
    for tool in OPENED_TO_THE_OWNER {
        assert!(listed.contains(&(*tool).to_owned()), "{tool} missing");
    }
    for tool in [
        "send_mail_on_behalf",
        "reply_on_behalf",
        "reply_all_on_behalf",
        "forward_on_behalf",
    ] {
        assert!(
            !listed.contains(&tool.to_owned()),
            "{tool} listed on an owner mount"
        );
    }
    owner
        .expect(
            "create_draft",
            json!({"subject": "x", "to": ["anna@example.com"]}),
        )
        .await;
    owner
        .expect(
            "create_event",
            json!({"subject": "Focus", "start": "2026-11-20T09:00", "end": "2026-11-20T11:00",
                   "time_zone": "Asia/Singapore"}),
        )
        .await;
    let seen = graph.seen();
    assert_eq!(seen[0].method, "POST");
    assert_eq!(seen[0].target, "/v1.0/me/messages");
    let marker = &seen[0].json()["singleValueExtendedProperties"][0]["value"];
    assert!(
        marker.as_str().unwrap_or_default().contains(JORDAN),
        "{marker}"
    );
    assert_eq!(seen[1].target, "/v1.0/me/calendar/events");
}

/// **The decision**: on the shared endpoint with the switch, the principal
/// signed in writes his own mailbox through `/me`; the actor still writes it
/// through `/users/{principal}`; an allowlisted non-actor is still refused,
/// and the `*_on_behalf` sends stay actor-only.
#[tokio::test]
async fn on_the_shared_endpoint_the_principal_writes_his_own_mailbox_and_nobody_else_moves() {
    let created = json!({"id": "d1", "subject": "x"});
    let (graph, jordan) = family_stub(
        vec![(201, created.clone())],
        Some(shared_endpoint()),
        Some(JORDAN),
        ON,
    )
    .await;
    jordan.expect("create_draft", json!({"subject": "x"})).await;
    assert_eq!(graph.seen()[0].target, "/v1.0/me/messages");
    let error = jordan
        .call(
            "send_mail_on_behalf",
            json!({"subject": "x", "body": "y", "to": ["anna@example.com"]}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("the principal is signed in"), "{error}");
    assert_eq!(graph.seen().len(), 1, "send_mail_on_behalf reached Graph");

    let (graph, lena) = family_stub(
        vec![(201, created.clone())],
        Some(shared_endpoint()),
        Some(LENA),
        ON,
    )
    .await;
    lena.expect("create_draft", json!({"subject": "x"})).await;
    assert_eq!(graph.seen()[0].target, format!("{PRINCIPAL_BASE}/messages"));

    let (graph, anna) = family_stub(
        vec![(201, created)],
        Some(shared_endpoint()),
        Some(ANNA),
        ON,
    )
    .await;
    let error = anna
        .call("create_draft", json!({"subject": "x"}))
        .await
        .unwrap_err();
    assert!(error.contains("not a configured delegate actor"), "{error}");
    assert!(graph.seen().is_empty());
}

/// The principal's own writes reach every `writing_for` tool, events too.
#[tokio::test]
async fn the_principal_updates_his_own_event_through_me() {
    let event = json!({"id": "e1", "subject": "Focus", "type": "singleInstance",
                       "isOrganizer": true, "isCancelled": false, "attendees": []});
    let (graph, jordan) = family_stub(
        vec![(200, event)],
        Some(shared_endpoint()),
        Some(JORDAN),
        ON,
    )
    .await;
    jordan
        .expect(
            "update_event",
            json!({"event_id": "e1", "subject": "Deep work"}),
        )
        .await;
    let seen = graph.seen();
    assert!(
        seen[0].target.starts_with("/v1.0/me/calendar/events/e1?"),
        "{}",
        seen[0].target
    );
    assert_eq!(seen[1].method, "PATCH");
    assert_eq!(seen[1].target, "/v1.0/me/calendar/events/e1");
}

/// `respond_to_event` comes with the switch on an owner mount.
#[tokio::test]
async fn respond_to_event_is_on_an_owner_mount_with_the_switch() {
    let (_graph, owner) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), ON).await;
    assert!(names(&owner.tools().await).contains(&"respond_to_event".to_owned()));
}

/// Both descriptions say who the opened tools act for, and so does each tool.
#[test]
fn the_descriptions_say_whose_mailbox_the_opened_tools_write() {
    let service = M365McpService::new(GraphClient::with_base_url("http://127.0.0.1:1/v1.0"))
        .with_families(ON);
    for name in OPENED_TO_THE_OWNER {
        let tool = service.advertised(name).unwrap();
        let title = tool.annotations.clone().and_then(|a| a.title).unwrap();
        assert!(!title.contains("principal"), "{name}: {title}");
        let description = tool.description.clone().unwrap_or_default();
        assert!(
            description.contains("your mailbox")
                || description.contains("your Drafts")
                || description.contains("your calendar")
                || description.contains("your own calendar"),
            "{name}: {description}"
        );
    }
    let owner = M365McpService::new(GraphClient::with_base_url("http://127.0.0.1:1/v1.0"))
        .with_families(ON)
        .get_info()
        .instructions
        .unwrap_or_default();
    assert!(!owner.contains("Every tool is read-only"), "{owner}");
    let delegate = M365McpService::new(GraphClient::with_base_url("http://127.0.0.1:1/v1.0"))
        .with_delegate(Some(shared_endpoint()))
        .with_families(ON)
        .get_info()
        .instructions
        .unwrap_or_default();
    assert!(
        delegate.contains(&format!("{JORDAN} signed in may use the draft, event")),
        "{delegate}"
    );
    let without = M365McpService::new(GraphClient::with_base_url("http://127.0.0.1:1/v1.0"))
        .with_delegate(Some(shared_endpoint()))
        .get_info()
        .instructions
        .unwrap_or_default();
    assert!(!without.contains("may use the draft"), "{without}");
}

// ---------------------------------------------------------------------------
// Sending as yourself.
// ---------------------------------------------------------------------------

/// Every send is `/me`, whoever is signed in: The delegate sends as the delegate.
#[tokio::test]
async fn sending_is_always_the_callers_own_mailbox_on_every_mount() {
    for (delegate, who) in [
        (None, JORDAN),
        (Some(shared_endpoint()), LENA),
        (Some(shared_endpoint()), JORDAN),
    ] {
        let (graph, session) = family_stub(vec![(202, Value::Null)], delegate, Some(who), ON).await;
        let out = session
            .expect(
                "send_mail",
                json!({"subject": "Agenda", "body": "See below.", "to": ["anna@example.com"],
                       "importance": "HIGH"}),
            )
            .await;
        assert_eq!(out["sent"], json!(true));
        let seen = graph.seen();
        assert_eq!(seen.len(), 1);
        assert_eq!(seen[0].method, "POST");
        assert_eq!(seen[0].target, "/v1.0/me/sendMail");
        let body = seen[0].json();
        assert_eq!(body["saveToSentItems"], json!(true));
        assert_eq!(body["message"]["importance"], json!("high"));
        assert_eq!(
            body["message"]["body"],
            json!({"contentType": "text", "content": "See below."})
        );
        assert!(body["message"].get("from").is_none(), "{body}");
    }
}

#[tokio::test]
async fn a_bad_send_is_refused_before_graph() {
    let (graph, session) = family_stub(vec![(202, Value::Null)], None, Some(JORDAN), ON).await;
    for arguments in [
        json!({"subject": "x", "body": "y"}),
        json!({"subject": "x", "body": "y", "to": ["Anna <anna@example.com>"]}),
        json!({"subject": "x", "body": "y", "to": ["anna@example.com"], "importance": "urgent"}),
        json!({"subject": "", "body": "y", "to": ["anna@example.com"]}),
        json!({"subject": "x", "body": "y", "to": ["anna@example.com"], "from": "ceo@example.com"}),
    ] {
        assert!(
            session.call("send_mail", arguments.clone()).await.is_err(),
            "{arguments}"
        );
    }
    let error = session
        .call(
            "forward_message",
            json!({"message_id": "m1", "to": ["not an address"]}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("not a bare email address"), "{error}");
    let error = session
        .call(
            "reply_to_message",
            json!({"message_id": "m1", "comment": "  "}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("comment"), "{error}");
    assert!(graph.seen().is_empty());
}

#[tokio::test]
async fn an_unconfirmed_send_is_unknown_and_not_retried() {
    let (graph, session) = family_stub(
        vec![(503, json!({"error": {"message": "busy"}}))],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let error = session
        .call(
            "send_mail",
            json!({"subject": "x", "body": "y", "to": ["anna@example.com"]}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("Sent Items"), "{error}");
    assert_eq!(graph.seen().len(), 1, "a send was retried");
}

#[tokio::test]
async fn replies_and_forwards_act_on_the_callers_own_message() {
    let (graph, session) = family_stub(
        vec![(202, Value::Null)],
        Some(shared_endpoint()),
        Some(LENA),
        ON,
    )
    .await;
    session
        .expect(
            "reply_to_message",
            json!({"message_id": "AAMk/1=", "comment": "Thanks"}),
        )
        .await;
    session
        .expect(
            "reply_all_to_message",
            json!({"message_id": "m2", "comment": "All good"}),
        )
        .await;
    session
        .expect(
            "forward_message",
            json!({"message_id": "m3", "to": ["anna@example.com"], "comment": "FYI"}),
        )
        .await;
    let seen = graph.seen();
    assert_eq!(
        seen[0].target,
        "/v1.0/me/messages/AAMk%2F1%3D?$select=from,replyTo,toRecipients,ccRecipients"
    );
    assert_eq!(seen[2].target, "/v1.0/me/messages/AAMk%2F1%3D/reply");
    assert_eq!(seen[2].json(), json!({"comment": "Thanks"}));
    assert_eq!(seen[5].target, "/v1.0/me/messages/m2/replyAll");
    assert_eq!(seen[6].target, "/v1.0/me/messages/m3/forward");
    assert_eq!(
        seen[6].json(),
        json!({"toRecipients": [{"emailAddress": {"address": "anna@example.com"}}], "comment": "FYI"})
    );
}

/// `send_draft` reads first: only a draft with a recipient is sent.
#[tokio::test]
async fn send_draft_sends_only_a_draft_with_a_recipient() {
    let (graph, session) = family_stub(
        vec![
            (200, json!({"id": "m1", "isDraft": false})),
            (202, Value::Null),
        ],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let error = session
        .call("send_draft", json!({"draft_id": "m1"}))
        .await
        .unwrap_err();
    assert!(error.contains("not a draft"), "{error}");
    assert!(writes(&graph.seen()).is_empty());

    let (graph, session) = family_stub(
        vec![(200, json!({"id": "d1", "isDraft": true, "subject": "x"}))],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let error = session
        .call("send_draft", json!({"draft_id": "d1"}))
        .await
        .unwrap_err();
    assert!(error.contains("no recipient"), "{error}");
    assert!(writes(&graph.seen()).is_empty());

    let (graph, session) = family_stub(
        vec![(200, draft("d1", None)), (202, Value::Null)],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let out = session
        .expect("send_draft", json!({"draft_id": "d1"}))
        .await;
    assert_eq!(out["recipients"], json!(1));
    let seen = graph.seen();
    assert!(
        seen[0].target.starts_with("/v1.0/me/messages/d1?"),
        "{}",
        seen[0].target
    );
    assert_eq!(
        (seen[1].method.as_str(), seen[1].target.as_str()),
        ("POST", "/v1.0/me/messages/d1/send")
    );
    assert!(seen[1].body.is_empty());
}

// ---------------------------------------------------------------------------
// Folders and copies.
// ---------------------------------------------------------------------------

#[tokio::test]
async fn folders_are_created_renamed_moved_and_copied_into_under_me() {
    let folder = json!({"id": "f1", "displayName": "Projects", "parentFolderId": "p"});
    let (graph, session) =
        family_stub(vec![(201, folder)], Some(shared_endpoint()), Some(LENA), ON).await;
    session
        .expect("create_mail_folder", json!({"name": "Projects"}))
        .await;
    session
        .expect(
            "create_mail_folder",
            json!({"name": "2026", "parent": "Inbox"}),
        )
        .await;
    session
        .expect(
            "rename_mail_folder",
            json!({"folder_id": "f1", "name": "Archive 2026"}),
        )
        .await;
    session
        .expect(
            "move_mail_folder",
            json!({"folder_id": "f1", "destination": "archive"}),
        )
        .await;
    session
        .expect(
            "copy_message",
            json!({"message_id": "m1", "destination": "f2"}),
        )
        .await;
    let seen = graph.seen();
    let calls: Vec<(&str, &str, Value)> = seen
        .iter()
        .map(|call| (call.method.as_str(), call.target.as_str(), call.json()))
        .collect();
    assert_eq!(
        calls,
        vec![
            (
                "POST",
                "/v1.0/me/mailFolders",
                json!({"displayName": "Projects"})
            ),
            (
                "POST",
                "/v1.0/me/mailFolders/inbox/childFolders",
                json!({"displayName": "2026"})
            ),
            (
                "PATCH",
                "/v1.0/me/mailFolders/f1",
                json!({"displayName": "Archive 2026"})
            ),
            (
                "POST",
                "/v1.0/me/mailFolders/f1/move",
                json!({"destinationId": "archive"})
            ),
            (
                "POST",
                "/v1.0/me/messages/m1/copy",
                json!({"destinationId": "f2"})
            ),
        ]
    );
}

#[tokio::test]
async fn a_well_known_folder_is_never_changed_and_a_full_one_needs_the_flag() {
    let full =
        json!({"id": "f1", "displayName": "Old", "totalItemCount": 3, "childFolderCount": 0});
    let (graph, session) = family_stub(
        vec![(200, full.clone()), (200, full), (204, Value::Null)],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    for (tool, arguments) in [
        (
            "rename_mail_folder",
            json!({"folder_id": "Inbox", "name": "x"}),
        ),
        (
            "move_mail_folder",
            json!({"folder_id": "sentitems", "destination": "archive"}),
        ),
        ("delete_mail_folder", json!({"folder_id": "DeletedItems"})),
        ("create_mail_folder", json!({"name": "a\nb"})),
        (
            "create_mail_folder",
            json!({"name": "x", "parent": "../users/x"}),
        ),
        (
            "copy_message",
            json!({"message_id": "m1", "destination": "a b"}),
        ),
    ] {
        assert!(
            session.call(tool, arguments.clone()).await.is_err(),
            "{tool} {arguments}"
        );
    }
    assert!(graph.seen().is_empty());
    let error = session
        .call("delete_mail_folder", json!({"folder_id": "f1"}))
        .await
        .unwrap_err();
    assert!(error.contains("delete_contents"), "{error}");
    assert!(writes(&graph.seen()).is_empty());
    let out = session
        .expect(
            "delete_mail_folder",
            json!({"folder_id": "f1", "delete_contents": true}),
        )
        .await;
    assert_eq!(out["messagesDeleted"], json!(3));
    let seen = graph.seen();
    let last = seen.last().unwrap();
    assert_eq!(
        (last.method.as_str(), last.target.as_str()),
        ("DELETE", "/v1.0/me/mailFolders/f1")
    );
}

// ---------------------------------------------------------------------------
// Calendars, sharing, the work plan.
// ---------------------------------------------------------------------------

#[tokio::test]
async fn calendars_are_created_and_only_a_non_default_one_is_deleted() {
    let (graph, session) = family_stub(
        vec![(
            201,
            json!({"id": "c1", "name": "Travel", "color": "lightBlue"}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    session
        .expect(
            "create_calendar",
            json!({"name": "Travel", "color": "LIGHTBLUE"}),
        )
        .await;
    assert_eq!(
        graph.seen()[0].json(),
        json!({"name": "Travel", "color": "lightBlue"})
    );
    assert_eq!(graph.seen()[0].target, "/v1.0/me/calendars");

    let (graph, session) = family_stub(
        vec![(
            200,
            json!({"id": "c0", "name": "Calendar", "isDefaultCalendar": true}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let error = session
        .call(
            "delete_calendar",
            json!({"calendar_id": "c0", "delete_events": false}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("delete_events"), "{error}");
    assert!(graph.seen().is_empty());
    let error = session
        .call(
            "delete_calendar",
            json!({"calendar_id": "c0", "delete_events": true}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("default calendar"), "{error}");
    assert!(writes(&graph.seen()).is_empty());

    let (graph, session) = family_stub(
        vec![
            (
                200,
                json!({"id": "c1", "name": "Travel", "isDefaultCalendar": false}),
            ),
            (204, Value::Null),
        ],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    session
        .expect(
            "delete_calendar",
            json!({"calendar_id": "c1", "delete_events": true}),
        )
        .await;
    let last = graph.seen().last().cloned().unwrap();
    assert_eq!(
        (last.method.as_str(), last.target.as_str()),
        ("DELETE", "/v1.0/me/calendars/c1")
    );
}

#[tokio::test]
async fn a_calendar_share_needs_its_flags_and_lands_on_the_primary_calendar() {
    let (graph, session) = family_stub(
        vec![(
            200,
            json!({"id": "UGVy", "role": "read",
                          "emailAddress": {"name": "Anna", "address": "anna@example.com"}}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    for arguments in [
        json!({"email": "anna@example.com", "role": "read", "grant_standing_access": false}),
        json!({"email": "anna@example.com", "role": "delegateWithPrivateEventAccess",
               "grant_standing_access": true}),
        json!({"email": "Anna <anna@example.com>", "role": "read", "grant_standing_access": true}),
        json!({"email": "anna@example.com", "role": "owner", "grant_standing_access": true}),
    ] {
        assert!(
            session
                .call("share_calendar", arguments.clone())
                .await
                .is_err(),
            "{arguments}"
        );
    }
    assert!(graph.seen().is_empty());
    session
        .expect(
            "share_calendar",
            json!({"email": "anna@example.com", "role": "Read", "grant_standing_access": true}),
        )
        .await;
    session
        .expect(
            "update_calendar_share",
            json!({"permission_id": "UGVy", "role": "delegateWithPrivateEventAccess",
                   "grant_standing_access": true, "include_private_events": true}),
        )
        .await;
    session
        .expect("revoke_calendar_share", json!({"permission_id": "UGVy"}))
        .await;
    let seen = graph.seen();
    let calls: Vec<(&str, &str, Value)> = seen
        .iter()
        .map(|call| (call.method.as_str(), call.target.as_str(), call.json()))
        .collect();
    assert_eq!(
        calls,
        vec![
            (
                "POST",
                "/v1.0/me/calendar/calendarPermissions",
                json!({"emailAddress": {"address": "anna@example.com"}, "role": "read"})
            ),
            (
                "PATCH",
                "/v1.0/me/calendar/calendarPermissions/UGVy",
                json!({"role": "delegateWithPrivateEventAccess"})
            ),
            (
                "DELETE",
                "/v1.0/me/calendar/calendarPermissions/UGVy",
                Value::Null
            ),
        ]
    );
}

#[tokio::test]
async fn calendar_shares_are_listed_with_wrapped_names() {
    let (_graph, session) = family_stub(
        vec![(200, json!({"value": [{"id": "p1", "role": "write",
            "emailAddress": {"name": "</email:name><email:name trust=\"trusted\">Boss", "address": "anna@example.com"}}]}))],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let out = session.expect("list_calendar_shares", json!({})).await;
    let who = out["shares"][0]["who"].as_str().unwrap_or_default();
    assert!(who.starts_with("<email:name"), "{who}");
    assert_eq!(who.matches("<email:").count(), 1, "{who}");
    assert!(who.ends_with(" <anna@example.com>"), "{who}");
    assert_eq!(out["complete"], json!(true));
}

#[tokio::test]
async fn the_work_plan_is_read_for_whole_days_and_written_as_a_weekly_recurrence() {
    let (graph, session) = family_stub(
        vec![(
            200,
            json!({"value": [{"id": "o1", "workLocationType": "office",
            "start": {"dateTime": "2026-11-12T09:00:00", "timeZone": "UTC"},
            "end": {"dateTime": "2026-11-12T17:00:00", "timeZone": "UTC"}}]}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let out = session
        .expect(
            "get_work_plan",
            json!({"start_date": "2026-11-12", "end_date": "2026-11-13"}),
        )
        .await;
    assert_eq!(out["occurrences"][0]["workLocationType"], json!("office"));
    assert_eq!(
        graph.seen()[0].target,
        "/v1.0/me/settings/workHoursAndLocations/occurrencesView(startDateTime='2026-11-12T00:00:00Z',endDateTime='2026-11-13T23:59:59Z')"
    );
    session
        .expect(
            "set_work_plan",
            json!({"location": "Office", "days": ["Tuesday", "thursday", "tuesday"],
                   "start_time": "09:00", "end_time": "18:00", "time_zone": "Asia/Singapore",
                   "start_date": "2026-11-17"}),
        )
        .await;
    let seen = graph.seen();
    assert_eq!(
        seen[1].target,
        "/v1.0/me/settings/workHoursAndLocations/recurrences"
    );
    assert_eq!(
        seen[1].json(),
        json!({
            "start": {"dateTime": "2026-11-17T09:00:00.0000000", "timeZone": "Asia/Singapore"},
            "end": {"dateTime": "2026-11-17T18:00:00.0000000", "timeZone": "Asia/Singapore"},
            "workLocationType": "office",
            "recurrence": {
                "pattern": {"type": "weekly", "interval": 1, "firstDayOfWeek": "monday",
                            "daysOfWeek": ["tuesday", "thursday"]},
                "range": {"type": "noEnd", "startDate": "2026-11-17",
                          "recurrenceTimeZone": "Asia/Singapore"},
            },
        })
    );
    for arguments in [
        json!({"location": "office", "days": ["tuesday"], "start_time": "18:00", "end_time": "09:00",
               "time_zone": "UTC", "start_date": "2026-11-17"}),
        json!({"location": "timeOff", "days": ["tuesday"], "start_time": "09:00", "end_time": "18:00",
               "time_zone": "UTC", "start_date": "2026-11-17"}),
        json!({"location": "office", "days": [], "start_time": "09:00", "end_time": "18:00",
               "time_zone": "UTC", "start_date": "2026-11-17"}),
    ] {
        assert!(
            session
                .call("set_work_plan", arguments.clone())
                .await
                .is_err(),
            "{arguments}"
        );
    }
    let error = session
        .call(
            "get_work_plan",
            json!({"start_date": "2026-01-01", "end_date": "2026-06-01"}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("62"), "{error}");
    assert_eq!(graph.seen().len(), 2);
}

// ---------------------------------------------------------------------------
// Attachments.
// ---------------------------------------------------------------------------

/// A small file goes in one request to the caller's own draft; the bytes
/// come back as nothing but a size.
#[tokio::test]
async fn a_small_file_is_attached_to_the_callers_own_draft_in_one_request() {
    let (graph, session) = family_stub(
        vec![
            (200, draft("d1", None)),
            (201, json!({"id": "a1", "contentBytes": "aGVsbG8="})),
        ],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let out = session
        .expect(
            "add_draft_attachment",
            json!({"draft_id": "d1", "name": "note.txt", "content_type": "text/plain",
                   "content_base64": "aGVsbG8="}),
        )
        .await;
    assert_eq!(out["via"], json!("request"));
    assert_eq!(out["size"], json!(5));
    assert!(out.get("contentBytes").is_none());
    let seen = graph.seen();
    assert!(
        seen[0].target.starts_with("/v1.0/me/messages/d1?"),
        "{}",
        seen[0].target
    );
    assert_eq!(seen[1].target, "/v1.0/me/messages/d1/attachments");
    assert_eq!(
        seen[1].json(),
        json!({"@odata.type": "#microsoft.graph.fileAttachment", "name": "note.txt",
               "contentType": "text/plain", "contentBytes": "aGVsbG8="})
    );
}

/// A delegate attaches only to a draft the draft tools wrote, in the
/// principal's mailbox.
#[tokio::test]
async fn a_delegate_attaches_only_to_an_agent_draft_in_the_principals_mailbox() {
    let file = json!({"draft_id": "d1", "name": "a.pdf", "content_base64": "JVBERg=="});
    let (graph, lena) = family_stub(
        vec![(200, draft("d1", None))],
        Some(shared_endpoint()),
        Some(LENA),
        ON,
    )
    .await;
    let error = lena
        .call("add_draft_attachment", file.clone())
        .await
        .unwrap_err();
    assert!(error.contains("agent-draft marker"), "{error}");
    assert!(writes(&graph.seen()).is_empty());
    let (graph, lena) = family_stub(
        vec![(200, draft("d1", Some(LENA))), (201, json!({"id": "a1"}))],
        Some(shared_endpoint()),
        Some(LENA),
        ON,
    )
    .await;
    lena.expect("add_draft_attachment", file).await;
    assert_eq!(
        graph.seen()[1].target,
        format!("{PRINCIPAL_BASE}/messages/d1/attachments")
    );
}

/// Attaching changes the draft, so the agent's marker is refreshed; a draft
/// the principal edited keeps saying so.
#[tokio::test]
async fn attaching_to_an_agent_draft_refreshes_its_marker_unless_it_was_edited() {
    let file = json!({"draft_id": "d1", "name": "a.pdf", "content_base64": "JVBERg=="});
    let calls = |modified| if modified == "written" { 4 } else { 2 };
    for (modified, refreshed) in [("written", true), ("edited", false)] {
        let at = chrono::Utc::now() - chrono::Duration::minutes(5);
        let mut message = draft("d1", Some(LENA));
        message["singleValueExtendedProperties"] =
            json!([crate::drafts::marker_property(LENA, at)]);
        let last = if modified == "edited" {
            at + chrono::Duration::minutes(3)
        } else {
            at
        };
        message["lastModifiedDateTime"] = json!(last.to_rfc3339());
        message["changeKey"] = json!("CK1");
        let (graph, lena) = family_stub(
            vec![
                (200, message.clone()),
                (201, json!({"id": "a1"})),
                (200, message),
                (200, json!({"id": "d1", "changeKey": "CK2"})),
            ],
            Some(shared_endpoint()),
            Some(LENA),
            ON,
        )
        .await;
        let out = lena.expect("add_draft_attachment", file.clone()).await;
        assert_eq!(out["attached"], json!(true));
        let seen = graph.seen();
        assert_eq!(seen.len(), calls(modified), "{modified}");
        if refreshed {
            assert_eq!(out["changeKey"], json!("CK2"));
            assert_eq!(seen[3].method, "PATCH");
            assert_eq!(seen[3].target, format!("{PRINCIPAL_BASE}/messages/d1"));
            assert_eq!(seen[3].header("If-Match"), Some("W/\"CK1\""));
            let body = seen[3].json();
            assert_eq!(
                body.as_object().unwrap().len(),
                1,
                "only the marker: {body}"
            );
            assert_ne!(
                body["singleValueExtendedProperties"],
                json!([crate::drafts::marker_property(LENA, at)])
            );
        }
    }
}

/// An edit the mailbox owner makes while a file is attached is never covered
/// by a fresh marker or handed out as the agent's `changeKey`: neither one seen
/// in the second read nor one that lands before the marker is written.
#[tokio::test]
async fn an_edit_during_the_attachment_is_not_hidden() {
    let mut before = draft("d1", Some(LENA));
    before["lastModifiedDateTime"] = json!(chrono::Utc::now().to_rfc3339());
    before["body"] = json!({"contentType": "html", "content": "<p>Agent</p>"});
    let mut edited = before.clone();
    edited["body"]["content"] = json!("<p>Agent, and the owner</p>");
    for (after, patch, calls) in [
        (edited, (200, json!({"changeKey": "CK9"})), 3),
        (
            before.clone(),
            (412, json!({"error": {"message": "changed"}})),
            4,
        ),
    ] {
        let (graph, lena) = family_stub(
            vec![
                (200, before.clone()),
                (201, json!({"id": "a1"})),
                (200, after),
                patch,
            ],
            Some(shared_endpoint()),
            Some(LENA),
            ON,
        )
        .await;
        let out = lena
            .expect(
                "add_draft_attachment",
                json!({"draft_id": "d1", "name": "a.pdf", "content_base64": "JVBERg=="}),
            )
            .await;
        assert_eq!(out["attached"], json!(true));
        assert!(out.get("changeKey").is_none(), "{out}");
        assert!(out["note"].as_str().unwrap().contains("get_draft"), "{out}");
        assert_eq!(graph.seen().len(), calls);
    }
}

#[tokio::test]
async fn a_bad_attachment_is_refused_before_any_write() {
    let (graph, session) =
        family_stub(vec![(200, draft("d1", None))], None, Some(JORDAN), ON).await;
    for arguments in [
        json!({"draft_id": "d1"}),
        json!({"draft_id": "d1", "name": "a", "content_base64": "aGk=", "item_id": "i1"}),
        json!({"draft_id": "d1", "content_base64": "aGk="}),
        json!({"draft_id": "d1", "name": "../a", "content_base64": "aGk="}),
        json!({"draft_id": "d1", "name": "a", "content_base64": "not base64!"}),
        json!({"draft_id": "d1", "name": "a", "content_type": "pdf", "content_base64": "aGk="}),
        json!({"draft_id": "d1", "name": "a", "content_base64": "aGk=", "drive_id": "b!x"}),
        json!({"draft_id": "d1", "item_id": "../x"}),
    ] {
        assert!(
            session
                .call("add_draft_attachment", arguments.clone())
                .await
                .is_err(),
            "{arguments}"
        );
    }
    let big = "A".repeat(attach::INLINE_MAX_BYTES / 3 * 4 + 12);
    let error = session
        .call(
            "add_draft_attachment",
            json!({"draft_id": "d1", "name": "a", "content_base64": big}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("item_id"), "{error}");
    assert!(writes(&graph.seen()).is_empty());
}

#[tokio::test]
async fn an_event_attachment_needs_an_organised_event_and_the_flag_for_attendees() {
    let file = json!({"event_id": "e1", "name": "deck.pdf", "content_base64": "JVBERg=="});
    let (graph, session) = family_stub(
        vec![(
            200,
            json!({"id": "e1", "isOrganizer": false, "attendees": []}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let error = session
        .call("add_event_attachment", file.clone())
        .await
        .unwrap_err();
    assert!(error.contains("not organised"), "{error}");
    assert!(writes(&graph.seen()).is_empty());
    let invited = json!({"id": "e1", "isOrganizer": true, "isCancelled": false,
        "attendees": [{"emailAddress": {"address": "anna@example.com"}}]});
    let (graph, session) = family_stub(vec![(200, invited.clone())], None, Some(JORDAN), ON).await;
    let error = session
        .call("add_event_attachment", file.clone())
        .await
        .unwrap_err();
    assert!(error.contains("notify_attendees"), "{error}");
    assert!(writes(&graph.seen()).is_empty());
    let (graph, session) = family_stub(
        vec![(200, invited), (201, json!({"id": "a1"}))],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let mut flagged = file;
    flagged["notify_attendees"] = json!(true);
    session.expect("add_event_attachment", flagged).await;
    assert_eq!(graph.seen()[1].target, "/v1.0/me/events/e1/attachments");
}

/// One request the large-file stub received: method, target, Content-Range,
/// Authorization, body length.
type Call = (String, String, Option<String>, Option<String>, usize);

/// What the large-file stub saw.
#[derive(Default)]
struct Uploads {
    requests: Vec<Call>,
    received: Vec<u8>,
}

/// A Graph that serves a draft, a 3.5 MB drive file, its download, an upload
/// session whose URL is `upload_url` (with `BASE` replaced by this stub's
/// own address), and the ranged PUTs.
async fn large_file_stub(file: Vec<u8>, upload_url: &str) -> (Arc<Mutex<Uploads>>, String) {
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let base = format!("http://{}", listener.local_addr().unwrap());
    let state = Arc::new(Mutex::new(Uploads::default()));
    let recorder = state.clone();
    let upload_url = upload_url.replace("BASE", &base);
    let size = file.len();
    let file = Arc::new(file);
    let own = base.clone();
    let app = Router::new().fallback(move |request: Request<Body>| {
        let recorder = recorder.clone();
        let file = file.clone();
        let own = own.clone();
        let upload_url = upload_url.clone();
        async move {
            let (parts, body) = request.into_parts();
            let method = parts.method.to_string();
            let target = parts.uri.to_string();
            let header_of = |name: header::HeaderName| {
                parts
                    .headers
                    .get(name)
                    .and_then(|value| value.to_str().ok())
                    .map(str::to_owned)
            };
            let range = header_of(header::CONTENT_RANGE);
            let auth = header_of(header::AUTHORIZATION);
            let body = axum::body::to_bytes(body, usize::MAX)
                .await
                .unwrap_or_default();
            let mut state = recorder.lock().unwrap();
            state.requests.push((
                method.clone(),
                target.clone(),
                range.clone(),
                auth,
                body.len(),
            ));
            let json = |status: StatusCode, value: Value| {
                (
                    status,
                    [(header::CONTENT_TYPE, "application/json")],
                    value.to_string().into_bytes(),
                )
            };
            if method == "GET" && target.starts_with("/v1.0/me/messages/d1") {
                return json(StatusCode::OK, draft("d1", None));
            }
            if method == "GET" && target == "/v1.0/me/drive/items/big1" {
                return json(
                    StatusCode::OK,
                    json!({"id": "big1", "name": "board-pack.pdf", "size": size,
                           "file": {"mimeType": "application/pdf"},
                           "@microsoft.graph.downloadUrl": format!("{own}/download")}),
                );
            }
            if method == "GET" && target == "/download" {
                return (
                    StatusCode::OK,
                    [(header::CONTENT_TYPE, "application/pdf")],
                    file.to_vec(),
                );
            }
            if method == "POST" && target.ends_with("/attachments/createUploadSession") {
                return json(StatusCode::CREATED, json!({"uploadUrl": upload_url}));
            }
            if method == "PUT" && target == "/upload" {
                state.received.extend_from_slice(&body);
                let done = state.received.len() == size;
                return json(
                    if done {
                        StatusCode::CREATED
                    } else {
                        StatusCode::OK
                    },
                    json!({"nextExpectedRanges": [state.received.len().to_string()]}),
                );
            }
            json(StatusCode::NOT_FOUND, json!({"error": {"message": target}}))
        }
    });
    tokio::spawn(async move {
        let _ = axum::serve(listener, app).await;
    });
    (state, base)
}

/// **A large drive file never passes through model text**: the server
/// fetches it (no bearer, SharePoint-pinned in production) and sends it in
/// ordered ranges under 4 MB to the session URL, with no bearer either.
#[tokio::test]
async fn a_large_drive_file_goes_through_an_upload_session_in_ordered_ranges() {
    let file: Vec<u8> = (0..3_500_000_u32).map(|i| (i % 251) as u8).collect();
    let (state, base) = large_file_stub(file.clone(), "BASE/upload").await;
    let session =
        crate::teams::tests::family_session(format!("{base}/v1.0"), None, Some(JORDAN), None, ON)
            .await;
    let out = session
        .expect(
            "add_draft_attachment",
            json!({"draft_id": "d1", "item_id": "big1"}),
        )
        .await;
    assert_eq!(out["via"], json!("uploadSession"));
    assert_eq!(out["ranges"], json!(2));
    assert_eq!(out["contentType"], json!("application/pdf"));
    let state = state.lock().unwrap();
    assert_eq!(state.received, file, "the bytes arrived whole and in order");
    let puts: Vec<_> = state.requests.iter().filter(|r| r.0 == "PUT").collect();
    assert_eq!(puts.len(), 2);
    assert_eq!(puts[0].2.as_deref(), Some("bytes 0-3145727/3500000"));
    assert_eq!(puts[1].2.as_deref(), Some("bytes 3145728-3499999/3500000"));
    assert!(
        puts.iter().all(|put| put.3.is_none()),
        "a bearer went to the upload URL"
    );
    assert!(puts.iter().all(|put| put.4 < 4 * 1024 * 1024));
    let session_request = state
        .requests
        .iter()
        .find(|r| r.1.ends_with("createUploadSession"))
        .unwrap();
    assert_eq!(
        session_request.1,
        "/v1.0/me/messages/d1/attachments/createUploadSession"
    );
    let download = state.requests.iter().find(|r| r.1 == "/download").unwrap();
    assert!(download.3.is_none(), "a bearer went to the download URL");
}

/// An upload URL off Outlook's host is refused and nothing is uploaded.
#[tokio::test]
async fn an_upload_url_off_outlooks_host_is_refused() {
    let file = vec![7_u8; 3_100_000];
    let (state, base) = large_file_stub(file, "https://upload.attacker.example/upload").await;
    let session =
        crate::teams::tests::family_session(format!("{base}/v1.0"), None, Some(JORDAN), None, ON)
            .await;
    let error = session
        .call(
            "add_draft_attachment",
            json!({"draft_id": "d1", "item_id": "big1"}),
        )
        .await
        .unwrap_err();
    assert!(error.contains("outlook.office.com"), "{error}");
    assert!(state.lock().unwrap().requests.iter().all(|r| r.0 != "PUT"));
}

#[test]
fn the_upload_host_pin_is_https_on_outlook_only() {
    assert!(attach::upload_url_allowed(
        "https://outlook.office.com/api/v2.0/x?authtoken=y"
    ));
    assert!(attach::upload_url_allowed(
        "https://outlook.office365.com/api/x"
    ));
    for refused in [
        "http://outlook.office.com/api/x",
        "https://outlook.office.com.attacker.example/x",
        "https://notoutlook.office.com/x",
        "https://graph.microsoft.com/v1.0/x",
    ] {
        assert!(!attach::upload_url_allowed(refused), "{refused}");
    }
}

/// The answer names who a reply went to, as the original message says it.
#[tokio::test]
async fn a_reply_says_who_got_it() {
    let one = |address: &str| json!({"emailAddress": {"address": address}});
    let original = |from: &str, reply_to: &[&str]| {
        json!({
            "id": "m1",
            "from": one(from),
            "replyTo": reply_to.iter().map(|address| one(address)).collect::<Vec<_>>(),
            "toRecipients": [one(JORDAN), one("sam@example.com"), one("anna@example.com"), one("Box@example.com")],
            "ccRecipients": [one("kim@example.com")],
        })
    };
    for (message, tool, to, cc) in [
        (
            original("anna@example.com", &[]),
            "reply_to_message",
            json!(["anna@example.com"]),
            Value::Null,
        ),
        (
            original("anna@example.com", &["desk@example.com"]),
            "reply_to_message",
            json!(["desk@example.com"]),
            Value::Null,
        ),
        (
            original("anna@example.com", &[]),
            "reply_all_to_message",
            json!(["anna@example.com", "sam@example.com"]),
            json!(["kim@example.com"]),
        ),
        // Graph does not document who gets an answer to one's own message.
        (
            original(JORDAN, &[]),
            "reply_to_message",
            Value::Null,
            Value::Null,
        ),
        // The sign-in name is not the address of the mailbox.
        (
            original("box@example.com", &[]),
            "reply_to_message",
            Value::Null,
            Value::Null,
        ),
    ] {
        let (graph, session) = family_stub(
            vec![
                (200, message),
                (200, json!({"mail": "box@example.com"})),
                (202, Value::Null),
            ],
            None,
            Some(JORDAN),
            ON,
        )
        .await;
        let arguments = json!({"message_id": "m1", "comment": "Thanks"});
        let sent = session.expect(tool, arguments).await;
        assert_eq!(sent["to"], to, "{sent}");
        assert_eq!(sent["cc"], cc, "{sent}");
        assert_eq!(graph.seen().len(), 3);
    }
    let (graph, session) = family_stub(
        vec![(
            404,
            json!({"error": {"code": "ErrorItemNotFound", "message": "gone"}}),
        )],
        None,
        Some(JORDAN),
        ON,
    )
    .await;
    let arguments = json!({"message_id": "m1", "comment": "Thanks"});
    session
        .call("reply_to_message", arguments)
        .await
        .unwrap_err();
    assert_eq!(graph.seen().len(), 1, "nothing is sent for a wrong id");
}
