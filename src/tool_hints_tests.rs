//! Every tool's MCP behaviour hints, pinned in one table.
//!
//! The convention, shared with the other MCP servers of this fleet:
//!
//! - `readOnlyHint` only when the call changes no state anywhere: not in
//!   Microsoft 365 and not on this server. A workbook session is state.
//! - `destructiveHint` when existing data may be deleted, overwritten,
//!   replaced or cleared; `false` when the call only adds. Sending mail or a
//!   chat message is additive; that it cannot be taken back is what
//!   `openWorldHint` says.
//! - `idempotentHint` when repeating the same call with the same arguments
//!   has no further effect.
//! - `openWorldHint` when the call reaches other people or changes what they
//!   can see or open: sending, replying, forwarding, chat and channel posts and
//!   their edits, events with attendees and responses to them, calendar
//!   shares, sharing links, invitations and permissions, published pages,
//!   presence, status and profile, automatic replies. Reads are `false`: they
//!   reach nobody and return only what the signed-in user's own access covers.
//!
//! All four are set on every tool. The test fails when a tool is added
//! without a row here, or a row outlives its tool.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use crate::config::{Delegate, Families};
use crate::graph::GraphClient;
use crate::mcp::M365McpService;

/// (name, readOnly, destructive, idempotent, openWorld)
const EXPECTED_HINTS: &[(&str, bool, bool, bool, bool)] = &[
    ("add_chat_member", false, false, false, true),
    ("add_checklist_item", false, false, false, false),
    ("add_draft_attachment", false, false, false, false),
    ("add_event_attachment", false, false, false, true),
    ("add_linked_resource", false, false, false, false),
    ("add_table_rows", false, false, false, false),
    ("add_task_attachment", false, false, false, false),
    ("add_worksheet", false, false, false, false),
    ("adopt_draft", false, false, false, false),
    ("append_to_page", false, false, false, false),
    ("calculate_workbook", false, false, true, false),
    ("call_workbook_function", true, false, true, false),
    ("cancel_event", false, true, false, true),
    ("cancel_upload_session", false, true, true, false),
    ("chats_unread_summary", true, false, true, false),
    ("checkin_file", false, false, true, false),
    ("checkout_file", false, false, true, false),
    ("clear_my_presence", false, true, true, true),
    ("clear_status_message", false, true, true, true),
    ("clear_workbook_table_filters", false, false, true, false),
    ("close_workbook_session", false, false, true, false),
    ("convert_file", true, false, true, false),
    ("copilot_retrieve", true, false, true, false),
    ("copy_item", false, true, false, false),
    ("copy_message", false, false, false, false),
    ("copy_page_to_section", false, false, false, false),
    ("create_calendar", false, false, false, false),
    ("create_chat", false, false, false, true),
    ("create_contact", false, false, false, false),
    ("create_contact_folder", false, false, false, false),
    ("create_draft", false, false, false, false),
    ("create_event", false, false, false, true),
    ("create_folder", false, false, false, false),
    ("create_inbox_rule", false, true, false, false),
    ("create_list_item", false, false, false, false),
    ("create_mail_folder", false, false, false, false),
    ("create_master_category", false, false, false, false),
    ("create_notebook", false, false, false, false),
    ("create_online_meeting", false, false, false, false),
    ("create_page", false, false, false, false),
    ("create_plan", false, false, false, false),
    ("create_planner_bucket", false, false, false, false),
    ("create_planner_task", false, false, false, true),
    ("create_reply_all_draft", false, false, false, false),
    ("create_reply_draft", false, false, false, false),
    ("create_section", false, false, false, false),
    ("create_section_group", false, false, false, false),
    ("create_sharing_link", false, false, true, true),
    ("create_site_page", false, false, false, false),
    ("create_task", false, false, false, false),
    ("create_task_list", false, false, false, false),
    ("create_workbook_table", false, false, false, false),
    ("delete_calendar", false, true, false, false),
    ("delete_channel_message", false, true, false, true),
    ("delete_chat_message", false, true, false, true),
    ("delete_checklist_item", false, true, true, false),
    ("delete_contact", false, true, true, false),
    ("delete_contact_folder", false, true, true, false),
    ("delete_draft", false, true, false, false),
    ("delete_event", false, true, false, true),
    ("delete_focused_inbox_override", false, true, true, false),
    ("delete_inbox_rule", false, true, true, false),
    ("delete_item", false, true, true, false),
    ("delete_linked_resource", false, true, true, false),
    ("delete_list_item", false, true, true, false),
    ("delete_mail_folder", false, true, false, false),
    ("delete_master_category", false, true, true, false),
    ("delete_page", false, true, true, false),
    ("delete_planner_bucket", false, true, true, false),
    ("delete_planner_task", false, true, true, false),
    ("delete_site_page", false, true, true, false),
    ("delete_task", false, true, true, false),
    ("delete_task_attachment", false, true, true, false),
    ("discard_checkout", false, true, true, false),
    ("dismiss_reminder", false, false, true, false),
    ("download_attachment", true, false, true, false),
    ("edit_channel_message", false, true, true, true),
    ("edit_chat_message", false, true, true, true),
    ("filter_workbook_table", false, false, true, false),
    ("find_meeting_times", true, false, true, false),
    ("find_online_meeting", true, false, true, false),
    ("find_people", true, false, true, false),
    ("flag_message", false, false, true, false),
    ("follow_item", false, false, true, false),
    ("forward_event", false, false, false, true),
    ("forward_message", false, false, false, true),
    ("forward_on_behalf", false, false, false, true),
    ("get_attendance_report", true, false, true, false),
    ("get_channel", true, false, true, false),
    ("get_contact", true, false, true, false),
    ("get_contact_photo", true, false, true, false),
    ("get_draft", true, false, true, false),
    ("get_event", true, false, true, false),
    ("get_group", true, false, true, false),
    ("get_mail_tips", true, false, true, false),
    ("get_mailbox_settings", true, false, true, false),
    ("get_meeting_ai_insight", true, false, true, false),
    ("get_meeting_transcript", true, false, true, false),
    ("get_message", true, false, true, false),
    ("get_message_hosted_content", true, false, true, false),
    ("get_my_presence", true, false, true, false),
    ("get_my_settings", true, false, true, false),
    ("get_onenote_operation", true, false, true, false),
    ("get_online_meeting", true, false, true, false),
    ("get_org_contact", true, false, true, false),
    ("get_organization", true, false, true, false),
    ("get_page_content", true, false, true, false),
    ("get_people_settings", true, false, true, false),
    ("get_plan_categories", true, false, true, false),
    ("get_planner_task", true, false, true, false),
    ("get_presence", true, false, true, false),
    ("get_profile_photo", true, false, true, false),
    ("get_reminders", true, false, true, false),
    ("get_schedule", true, false, true, false),
    ("get_task", true, false, true, false),
    ("get_unread_summary", true, false, true, false),
    ("get_user", true, false, true, false),
    ("get_work_plan", true, false, true, false),
    ("get_workbook_chart_image", true, false, true, false),
    ("get_workbook_range", true, false, true, false),
    ("hide_chat", false, false, true, false),
    ("invite_to_item", false, false, false, true),
    ("list_associated_teams", true, false, true, false),
    ("list_attachments", true, false, true, false),
    ("list_attendance_reports", true, false, true, false),
    ("list_calendar_shares", true, false, true, false),
    ("list_calendars", true, false, true, false),
    ("list_channel_members", true, false, true, false),
    ("list_channel_messages", true, false, true, false),
    ("list_channel_replies", true, false, true, false),
    ("list_channels", true, false, true, false),
    ("list_chat_members", true, false, true, false),
    ("list_chat_messages", true, false, true, false),
    ("list_chats", true, false, true, false),
    ("list_checklist_items", true, false, true, false),
    ("list_contact_changes", true, false, true, false),
    ("list_contact_folders", true, false, true, false),
    ("list_contacts", true, false, true, false),
    ("list_drafts", true, false, true, false),
    ("list_event_attachments", true, false, true, false),
    ("list_event_changes", true, false, true, false),
    ("list_event_instances", true, false, true, false),
    ("list_events", true, false, true, false),
    ("list_focused_inbox_overrides", true, false, true, false),
    ("list_followed_items", true, false, true, false),
    ("list_group_members", true, false, true, false),
    ("list_group_settings", true, false, true, false),
    ("list_inbox_rules", true, false, true, false),
    ("list_item_permissions", true, false, true, false),
    ("list_joined_teams", true, false, true, false),
    ("list_linked_resources", true, false, true, false),
    ("list_mail_folders", true, false, true, false),
    ("list_master_categories", true, false, true, false),
    ("list_meeting_ai_insights", true, false, true, false),
    ("list_meeting_recordings", true, false, true, false),
    ("list_meeting_transcripts", true, false, true, false),
    ("list_message_changes", true, false, true, false),
    ("list_messages", true, false, true, false),
    ("list_my_devices", true, false, true, false),
    ("list_my_direct_reports", true, false, true, false),
    ("list_my_groups", true, false, true, false),
    ("list_my_licenses", true, false, true, false),
    ("list_my_planner_tasks", true, false, true, false),
    ("list_my_plans", true, false, true, false),
    ("list_notebook_sections", true, false, true, false),
    ("list_notebooks", true, false, true, false),
    ("list_pinned_messages", true, false, true, false),
    ("list_plan_buckets", true, false, true, false),
    ("list_plan_tasks", true, false, true, false),
    ("list_recent_meeting_transcripts", true, false, true, false),
    ("list_room_lists", true, false, true, false),
    ("list_rooms", true, false, true, false),
    ("list_section_groups", true, false, true, false),
    ("list_section_pages", true, false, true, false),
    ("list_supported_languages", true, false, true, false),
    ("list_supported_time_zones", true, false, true, false),
    ("list_task_attachments", true, false, true, false),
    ("list_task_changes", true, false, true, false),
    ("list_task_lists", true, false, true, false),
    ("list_tasks", true, false, true, false),
    ("list_team_members", true, false, true, false),
    ("list_tenants", true, false, true, false),
    ("list_workbook_charts", true, false, true, false),
    ("list_workbook_names", true, false, true, false),
    ("list_workbook_tables", true, false, true, false),
    ("list_worksheets", true, false, true, false),
    ("mark_chat_read", false, false, true, false),
    ("mark_chat_unread", false, false, true, false),
    ("move_item", false, false, true, false),
    ("move_mail_folder", false, false, false, false),
    ("move_message", false, true, false, false),
    ("open_workbook_session", false, false, false, false),
    ("pin_chat_message", false, false, false, true),
    ("promote_page_to_news", false, true, true, true),
    ("publish_site_page", false, false, true, true),
    ("remove_chat_member", false, true, false, true),
    ("remove_item_permission", false, true, true, true),
    ("remove_reaction", false, true, true, true),
    ("rename_chat", false, true, true, true),
    ("rename_item", false, false, true, false),
    ("rename_mail_folder", false, false, true, false),
    ("reply_all_on_behalf", false, false, false, true),
    ("reply_all_to_message", false, false, false, true),
    ("reply_on_behalf", false, false, false, true),
    ("reply_to_channel_message", false, false, false, true),
    ("reply_to_message", false, false, false, true),
    ("respond_to_event", false, false, false, true),
    ("restore_file_version", false, false, false, false),
    ("revoke_calendar_share", false, true, true, true),
    ("search_calendar", true, false, true, false),
    ("search_files", true, false, true, false),
    ("search_groups", true, false, true, false),
    ("search_messages", true, false, true, false),
    ("search_org_contacts", true, false, true, false),
    ("search_teams_messages", true, false, true, false),
    ("search_users", true, false, true, false),
    ("send_channel_message", false, false, false, true),
    ("send_chat_message", false, false, false, true),
    ("send_draft", false, false, false, true),
    ("send_mail", false, false, false, true),
    ("send_mail_on_behalf", false, false, false, true),
    ("set_automatic_replies", false, true, true, true),
    ("set_contact_photo", false, true, true, false),
    ("set_focused_inbox_override", false, true, true, false),
    ("set_message_categories", false, true, true, false),
    ("set_message_read", false, false, true, false),
    ("set_my_photo", false, true, true, true),
    ("set_my_presence", false, true, true, true),
    ("set_reaction", false, false, true, true),
    ("set_status_message", false, true, true, true),
    ("set_work_plan", false, false, false, false),
    ("share_calendar", false, false, false, true),
    ("sharepoint_drive_delta", true, false, true, false),
    ("sharepoint_get_drive", true, false, true, false),
    ("sharepoint_get_file_preview", true, false, true, false),
    ("sharepoint_get_item", true, false, true, false),
    ("sharepoint_get_item_analytics", true, false, true, false),
    ("sharepoint_get_list", true, false, true, false),
    ("sharepoint_get_list_item", true, false, true, false),
    ("sharepoint_get_my_onedrive", true, false, true, false),
    ("sharepoint_get_page", true, false, true, false),
    (
        "sharepoint_get_sensitivity_labels",
        true,
        false,
        true,
        false,
    ),
    ("sharepoint_get_site", true, false, true, false),
    ("sharepoint_get_thumbnails", true, false, true, false),
    ("sharepoint_list_drives", true, false, true, false),
    ("sharepoint_list_followed_sites", true, false, true, false),
    ("sharepoint_list_item_versions", true, false, true, false),
    ("sharepoint_list_items", true, false, true, false),
    ("sharepoint_list_items_delta", true, false, true, false),
    ("sharepoint_list_list_items", true, false, true, false),
    ("sharepoint_list_lists", true, false, true, false),
    ("sharepoint_list_pages", true, false, true, false),
    ("sharepoint_list_subsites", true, false, true, false),
    ("sharepoint_list_versions", true, false, true, false),
    ("sharepoint_read_file", true, false, true, false),
    ("sharepoint_reconcile", true, false, true, false),
    ("sharepoint_search_drive", true, false, true, false),
    ("sharepoint_search_sites", true, false, true, false),
    ("snooze_reminder", false, false, true, false),
    ("sort_workbook_table", false, false, true, false),
    ("start_upload_session", false, false, false, false),
    ("teams_digest", true, false, true, false),
    ("translate_exchange_ids", true, false, true, false),
    ("undelete_channel_message", false, false, false, true),
    ("undelete_chat_message", false, false, false, true),
    ("unfollow_item", false, false, true, false),
    ("unhide_chat", false, false, true, false),
    ("unpin_chat_message", false, true, true, true),
    ("update_calendar_share", false, true, true, true),
    ("update_channel", false, true, true, true),
    ("update_checklist_item", false, true, true, false),
    ("update_contact", false, true, true, false),
    ("update_draft", false, true, false, false),
    ("update_event", false, true, false, true),
    ("update_inbox_rule", false, true, true, false),
    ("update_item_permission", false, true, true, true),
    ("update_list_item", false, true, true, false),
    ("update_mailbox_settings", false, true, true, false),
    ("update_my_profile", false, true, true, true),
    ("update_online_meeting", false, true, true, false),
    ("update_plan_categories", false, true, true, false),
    ("update_planner_bucket", false, true, true, false),
    ("update_planner_task", false, true, true, false),
    ("update_planner_task_details", false, true, false, false),
    ("update_site_page", false, true, true, false),
    ("update_task", false, true, true, false),
    ("update_workbook_range", false, true, true, false),
    ("upload_file", false, true, false, false),
    ("upload_file_chunk", false, true, false, false),
    ("upload_session_status", true, false, true, false),
    ("whoami", true, false, true, false),
];

/// Every tool any mount can advertise: a delegate mount with SharePoint, event
/// responses and every family on, plus the guest-only `list_tenants`.
fn every_tool() -> Vec<rmcp::model::Tool> {
    let principal = "principal@example.test";
    let actors = vec!["delegate@example.test".to_owned()];
    let allowed = vec![principal.to_owned(), actors[0].clone()];
    let delegate = Delegate::new(principal, &actors, &allowed).unwrap();
    let service = M365McpService::new(GraphClient::with_base_url("http://127.0.0.1:1/v1.0"))
        .with_delegate(Some(delegate))
        .with_sharepoint(true)
        .with_event_responses(true)
        .with_families(Families::EVERY);
    let mut tools = service.advertised_tools();
    tools.extend(M365McpService::guest_router().list_all());
    tools
}

#[test]
fn every_tool_declares_all_four_hints_as_the_table_says() {
    let tools = every_tool();
    let mut listed: Vec<&str> = tools.iter().map(|tool| tool.name.as_ref()).collect();
    listed.sort_unstable();
    listed.dedup();
    let mut expected: Vec<&str> = EXPECTED_HINTS.iter().map(|row| row.0).collect();
    expected.sort_unstable();
    assert_eq!(
        listed, expected,
        "a tool was added or removed: give it a row in EXPECTED_HINTS"
    );
    let mut wrong = Vec::new();
    for tool in &tools {
        let row = EXPECTED_HINTS
            .iter()
            .find(|row| row.0 == tool.name.as_ref())
            .unwrap();
        let hints = tool
            .annotations
            .as_ref()
            .unwrap_or_else(|| panic!("{} has no annotations", tool.name));
        let actual = (
            hints.read_only_hint,
            hints.destructive_hint,
            hints.idempotent_hint,
            hints.open_world_hint,
        );
        if actual != (Some(row.1), Some(row.2), Some(row.3), Some(row.4)) {
            wrong.push(format!("{}: {actual:?}", tool.name));
        }
    }
    assert!(
        wrong.is_empty(),
        "hints differ from the table:\n{}",
        wrong.join("\n")
    );
}

/// The README's tool table is generated from the tools; this keeps it from
/// drifting. Every row names a tool with the access its hints give, and every
/// tool has a row.
#[test]
fn readme_tool_table_matches_expected_hints() {
    fn access(read_only: bool, destructive: bool, open_world: bool) -> String {
        let base = if read_only {
            "read"
        } else if destructive {
            "write · destructive"
        } else {
            "write · additive"
        };
        if open_world {
            format!("{base} · reaches others")
        } else {
            base.to_owned()
        }
    }
    let readme = include_str!("../README.md");
    let rows: Vec<(&str, &str)> = readme
        .lines()
        .filter_map(|line| line.strip_prefix("| `"))
        .filter_map(|line| {
            let (name, rest) = line.split_once("` | ")?;
            let (access, _) = rest.split_once(" | ")?;
            Some((name, access))
        })
        .filter(|(_, access)| access.starts_with("read") || access.starts_with("write"))
        .collect();
    for &(name, listed) in &rows {
        let row = EXPECTED_HINTS.iter().find(|row| row.0 == name);
        let row = row.unwrap_or_else(|| panic!("README lists {name}, which is not a tool"));
        assert_eq!(
            listed,
            access(row.1, row.2, row.4),
            "README access for {name}"
        );
    }
    for row in EXPECTED_HINTS {
        assert!(
            rows.iter().any(|(name, _)| *name == row.0),
            "{} has no row in the README tool table",
            row.0
        );
    }
}
