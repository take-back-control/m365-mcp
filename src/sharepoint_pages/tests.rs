//! Transport tests for the site page writes, through a real MCP session
//! against a recording stub Graph.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use serde_json::{Value, json};

use crate::config::Families;
use crate::delegate::tests::family_stub;
use crate::mailbox_settings::tests::{JORDAN, LENA, shared_endpoint};

const SITE: &str = "contoso.sharepoint.com,1,2";
const PAGES: &str = "/v1.0/sites/contoso.sharepoint.com,1,2/pages";

fn on() -> Families {
    crate::family::alone("sharepoint_write")
}

fn one_paragraph() -> Value {
    json!([{"columns": [[{"kind": "paragraph", "text": "Hello"}]]}])
}

fn calls() -> Vec<(&'static str, Value, &'static str, String)> {
    vec![
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "q3", "title": "Q3", "sections": one_paragraph()}),
            "POST",
            PAGES.to_owned(),
        ),
        (
            "update_site_page",
            json!({"site_id": SITE, "page_id": "P1", "title": "Q3 again"}),
            "PATCH",
            format!("{PAGES}/P1/microsoft.graph.sitePage"),
        ),
        (
            "publish_site_page",
            json!({"site_id": SITE, "page_id": "P1"}),
            "POST",
            format!("{PAGES}/P1/microsoft.graph.sitePage/publish"),
        ),
        (
            "promote_page_to_news",
            json!({"site_id": SITE, "page_id": "P1", "permanent": true}),
            "PATCH",
            format!("{PAGES}/P1/microsoft.graph.sitePage"),
        ),
        (
            "delete_site_page",
            json!({"site_id": SITE, "page_id": "P1"}),
            "DELETE",
            format!("{PAGES}/P1"),
        ),
    ]
}

/// Own access on every mount: one request, under `/sites/`, never
/// `/users/`, as the principal on his own mount and as the delegate or the principal on the
/// shared endpoint.
#[tokio::test]
async fn every_page_write_acts_with_the_callers_own_access_on_every_mount() {
    for (tool, arguments, method, target) in calls() {
        for (delegate, who) in [
            (None, JORDAN),
            (Some(shared_endpoint()), LENA),
            (Some(shared_endpoint()), JORDAN),
        ] {
            let (graph, session) =
                family_stub(vec![(200, json!({"id": "P1"}))], delegate, Some(who), on()).await;
            session
                .call(tool, arguments.clone())
                .await
                .unwrap_or_else(|error| panic!("{tool} as {who}: {error}"));
            let seen = graph.seen();
            assert_eq!(seen.len(), 1, "{tool}: {seen:?}");
            assert_eq!(seen[0].method, method, "{tool}");
            assert_eq!(seen[0].target, target, "{tool} as {who}");
        }
    }
}

/// The documented body: `@odata.type`, a `.aspx` name, the layout, one text
/// web part per column with a fresh GUID, the grid widths of the layout,
/// and every character escaped.
#[tokio::test]
async fn a_page_is_created_as_escaped_text_web_parts_in_the_documented_shape() {
    let (graph, session) = family_stub(
        vec![(201, json!({"id": "P9", "name": "q3.aspx", "title": "Q3 <b>", "publishingState": {"level": "checkedOut"}}))],
        None,
        Some(JORDAN),
        on(),
    )
    .await;
    let out = session
        .expect(
            "create_site_page",
            json!({
                "site_id": SITE, "name": "q3-update", "title": "Q3 & beyond",
                "description": "The quarter", "page_layout": "Article",
                "sections": [
                    {"columns": [[
                        {"kind": "heading", "text": "Results <script>", "level": 3},
                        {"kind": "paragraph", "text": "Line one\nLine \"two\" & 'three'"}
                    ]]},
                    {"layout": "oneThirdRightColumn", "columns": [
                        [{"kind": "bullets", "items": ["<a href=x>a</a>", "b"]}],
                        [{"kind": "numbered", "items": ["one"]}]
                    ]}
                ]
            }),
        )
        .await;
    let body = graph.seen()[0].json();
    assert_eq!(body["@odata.type"], json!("#microsoft.graph.sitePage"));
    assert_eq!(body["name"], json!("q3-update.aspx"));
    assert_eq!(body["title"], json!("Q3 & beyond"));
    assert_eq!(body["description"], json!("The quarter"));
    assert_eq!(body["pageLayout"], json!("article"));
    let sections = body["canvasLayout"]["horizontalSections"]
        .as_array()
        .unwrap();
    assert_eq!(sections.len(), 2);
    assert_eq!(sections[0]["layout"], json!("oneColumn"));
    assert_eq!(sections[0]["columns"][0]["width"], json!(12));
    assert_eq!(
        sections[0]["columns"][0]["webparts"][0]["innerHtml"],
        json!(
            "<h3>Results &lt;script&gt;</h3><p>Line one<br>Line &quot;two&quot; &amp; &#39;three&#39;</p>"
        )
    );
    assert_eq!(sections[1]["layout"], json!("oneThirdRightColumn"));
    assert_eq!(sections[1]["columns"][0]["width"], json!(8));
    assert_eq!(sections[1]["columns"][1]["width"], json!(4));
    assert_eq!(
        sections[1]["columns"][0]["webparts"][0]["innerHtml"],
        json!("<ul><li>&lt;a href=x&gt;a&lt;/a&gt;</li><li>b</li></ul>")
    );
    assert_eq!(
        sections[1]["columns"][1]["webparts"][0]["innerHtml"],
        json!("<ol><li>one</li></ol>")
    );
    let id = sections[0]["columns"][0]["webparts"][0]["id"]
        .as_str()
        .unwrap();
    let shape: Vec<usize> = id.split('-').map(str::len).collect();
    assert_eq!(shape, [8, 4, 4, 4, 12], "{id}");
    assert_ne!(
        id,
        sections[1]["columns"][0]["webparts"][0]["id"]
            .as_str()
            .unwrap(),
        "every web part gets its own id"
    );
    assert_eq!(out["page"]["id"], json!("P9"));
    assert!(
        out["page"]["title"]
            .as_str()
            .unwrap()
            .starts_with("<email:title")
    );
}

/// No caller text can open an element: every `<` in what reaches Graph is
/// one this module wrote.
#[tokio::test]
async fn caller_text_cannot_carry_markup_onto_a_page() {
    let hostile = "<img src=x onerror=alert(1)><script>fetch('//evil')</script>";
    let (graph, session) =
        family_stub(vec![(201, json!({"id": "P1"}))], None, Some(JORDAN), on()).await;
    session
        .expect(
            "create_site_page",
            json!({"site_id": SITE, "name": "x", "title": "x",
                   "sections": [{"columns": [[{"kind": "paragraph", "text": hostile}]]}]}),
        )
        .await;
    let html =
        graph.seen()[0].json()["canvasLayout"]["horizontalSections"][0]["columns"][0]["webparts"]
            [0]["innerHtml"]
            .as_str()
            .unwrap()
            .to_owned();
    assert_eq!(html.matches('<').count(), 2, "{html}");
    assert!(html.starts_with("<p>") && html.ends_with("</p>"), "{html}");
}

/// The whole canvas is replaced by an update, which says so by sending it;
/// a title-only update sends no canvas.
#[tokio::test]
async fn an_update_sends_only_what_it_changes_and_a_canvas_whole() {
    let (graph, session) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), on()).await;
    session
        .expect(
            "update_site_page",
            json!({"site_id": SITE, "page_id": "P1", "description": "new"}),
        )
        .await;
    assert_eq!(
        graph.seen()[0].json(),
        json!({"@odata.type": "#microsoft.graph.sitePage", "description": "new"})
    );
    let (graph, session) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), on()).await;
    session
        .expect(
            "update_site_page",
            json!({"site_id": SITE, "page_id": "P1", "sections": one_paragraph()}),
        )
        .await;
    let body = graph.seen()[0].json();
    assert_eq!(
        body["canvasLayout"]["horizontalSections"][0]["columns"][0]["webparts"][0]["innerHtml"],
        json!("<p>Hello</p>")
    );
    assert!(body.get("title").is_none());
}

#[tokio::test]
async fn promotion_is_one_way_and_sends_exactly_news() {
    let (graph, session) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), on()).await;
    session
        .expect(
            "promote_page_to_news",
            json!({"site_id": SITE, "page_id": "P1", "permanent": true}),
        )
        .await;
    assert_eq!(
        graph.seen()[0].json(),
        json!({"@odata.type": "#microsoft.graph.sitePage", "promotionKind": "newsPost"})
    );
}

/// Refused before Graph is asked.
#[tokio::test]
async fn a_bad_page_write_is_refused_before_any_request() {
    let paragraph = |text: &str| json!([{"columns": [[{"kind": "paragraph", "text": text}]]}]);
    let create =
        |sections: Value| json!({"site_id": SITE, "name": "x", "title": "x", "sections": sections});
    let eleven: Vec<Value> = (0..11).map(|_| json!({"columns": [[]]})).collect();
    let cases = [
        ("create_site_page", create(json!([]))),
        ("create_site_page", create(json!(eleven))),
        (
            "create_site_page",
            create(json!([{"layout": "twoColumns", "columns": [[]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"layout": "fourColumns", "columns": [[]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "image", "text": "x"}]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "heading", "text": "x", "level": 5}]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "heading", "text": "a\nb"}]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "bullets", "text": "x"}]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "bullets", "items": []}]]}])),
        ),
        (
            "create_site_page",
            create(json!([{"columns": [[{"kind": "paragraph", "text": " "}]]}])),
        ),
        ("create_site_page", create(paragraph("a\u{7}b"))),
        (
            "create_site_page",
            create(paragraph(&"x".repeat(super::MAX_PAGE_CHARS + 1))),
        ),
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "../x", "title": "x", "sections": one_paragraph()}),
        ),
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "a.b", "title": "x", "sections": one_paragraph()}),
        ),
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "x", "title": " ", "sections": one_paragraph()}),
        ),
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "x", "title": "a\nb", "sections": one_paragraph()}),
        ),
        (
            "create_site_page",
            json!({"site_id": SITE, "name": "x", "title": "x", "page_layout": "wiki", "sections": one_paragraph()}),
        ),
        (
            "create_site_page",
            json!({"site_id": "s/../x", "name": "x", "title": "x", "sections": one_paragraph()}),
        ),
        (
            "update_site_page",
            json!({"site_id": SITE, "page_id": "P1"}),
        ),
        (
            "update_site_page",
            json!({"site_id": SITE, "page_id": "P1?x", "title": "x"}),
        ),
        (
            "promote_page_to_news",
            json!({"site_id": SITE, "page_id": "P1", "permanent": false}),
        ),
        (
            "delete_site_page",
            json!({"site_id": SITE, "page_id": "P1", "user": "x"}),
        ),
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
async fn an_unconfirmed_page_write_is_unknown_and_not_retried() {
    for (tool, arguments, _, _) in calls() {
        let (graph, session) = family_stub(vec![(503, json!({}))], None, Some(JORDAN), on()).await;
        let error = session.call(tool, arguments).await.unwrap_err();
        assert!(error.contains("outcome is unknown"), "{tool}: {error}");
        assert_eq!(graph.seen().len(), 1, "{tool} retried");
    }
    let (_, session) = family_stub(vec![(403, json!({}))], None, Some(JORDAN), on()).await;
    let (tool, arguments, _, _) = calls().remove(0);
    let error = session.call(tool, arguments).await.unwrap_err();
    assert!(error.contains("Sites.ReadWrite.All"), "{error}");
}

/// Publishing and promotion reach the site's readers, so a client is told
/// they are open-world; delete and update are destructive.
#[tokio::test]
async fn the_annotations_say_what_reaches_readers() {
    let (_, session) = family_stub(vec![(200, json!({}))], None, Some(JORDAN), on()).await;
    for tool in session.tools().await {
        let name = tool["name"].as_str().unwrap();
        let annotations = &tool["annotations"];
        match name {
            "publish_site_page" | "promote_page_to_news" => {
                assert_eq!(annotations["openWorldHint"], json!(true), "{name}");
            }
            "delete_site_page" | "update_site_page" => {
                assert_eq!(annotations["destructiveHint"], json!(true), "{name}");
            }
            _ => {}
        }
    }
}
