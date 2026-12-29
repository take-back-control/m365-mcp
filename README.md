# m365-mcp

Connects an AI assistant to Microsoft 365 through Microsoft Graph: Outlook
mail, calendars, contacts, Teams, OneDrive, SharePoint and more, on behalf of
the person who signs in.

Part of [Take Back Control](https://github.com/take-back-control): self-hosted MCP servers
for services you run or own.

The default build reads mail, attachments, calendars and Teams. Everything
else is a **tool family** you switch on with an environment variable; each
family is off by default and asks for its own Graph scopes. An optional
**delegate mode** lets named people act on one principal's mailbox and
calendar through their Exchange delegate rights
([`docs/delegate-mode.md`](docs/delegate-mode.md)). Optional **guest tenants**
let users reach tenants they are a guest in.

## What it can do

The table lists all 291 tools with every family switched on. Depth per family
(arguments, limits, what is not covered) is in [`docs/tools.md`](docs/tools.md).
Clients load the whole tool list into the model's context: about 27 KB by
default and 340 KB with every family on, so switch on only what you need.

| Tool | Access | What it does |
|---|---|---|
| `add_chat_member` | write · additive · reaches others | Add one person to a group chat you are in, as yourself. |
| `add_checklist_item` | write · additive | Add a step to the checklist of one task in the signed-in user's own Microsoft To Do, on every mount: there is no route to anybody else's. |
| `add_draft_attachment` | write · additive | Attach a file to a draft, where the draft tools write: the principal's Drafts for a delegate (only a draft the draft tools wrote), your own otherwise (any… |
| `add_event_attachment` | write · additive · reaches others | Attach a file to an event, where the event tools write: the principal's calendar for a delegate, your own otherwise. |
| `add_linked_resource` | write · additive | Link a task in the signed-in user's own Microsoft To Do back to where it came from: an `https` URL (a mail's webLink, a document), the application it opens… |
| `add_table_rows` | write · additive | Append rows to the end of an Excel table (table: its name or id from list_workbook_tables). |
| `add_task_attachment` | write · additive | Attach a file (at most 3 MiB, as base64) to one of the signed-in user's own To Do tasks. |
| `add_worksheet` | write · additive | Add a worksheet (a new tab) to an Excel workbook: name 1 to 31 characters, none of [ ] : * ? |
| `adopt_draft` | write · additive | Take back an agent draft that a desktop mail client replaced. |
| `append_to_page` | write · additive | Add plain text to the end of one OneNote page: each line becomes a paragraph, and any markup is escaped and shown as typed. |
| `calculate_workbook` | write · additive | Recalculate an Excel workbook: calculation_type Recalculate (the default: what changed), Full or FullRebuild. |
| `call_workbook_function` | read | Compute one Excel function with Excel's own engine, hosted by a workbook the caller can open (nothing in it changes): e.g. pmt, fv, npv, xirr, networkDays,… |
| `cancel_event` | write · destructive · reaches others | Cancel a meeting the calendar's owner organises: Graph emails every attendee a cancellation, with `comment` when given, and moves the event to Deleted Items. |
| `cancel_upload_session` | write · destructive | Cancel an upload started with start_upload_session: the bytes sent so far are discarded and no file is created. |
| `chats_unread_summary` | read | Count unread Teams chats and return them newest first. |
| `checkin_file` | write · additive | Check a checked-out file back in, making the signed-in user's changes the new version others see, with an optional comment (kept with the version) and… |
| `checkout_file` | write · additive | Check a file out, so only the signed-in user can change it until it is checked in (checkin_file) or the checkout is discarded (discard_checkout). |
| `clear_my_presence` | write · destructive · reaches others | Clear the presence you set with set_my_presence, so Teams shows your presence from your activity again. |
| `clear_status_message` | write · destructive · reaches others | Clear your own Teams status message by setting it to empty text. |
| `clear_workbook_table_filters` | write · additive | Remove every filter on an Excel table, so all its rows show again for everyone with the workbook. |
| `close_workbook_session` | write · additive | Close a workbook session open_workbook_session opened on this file. |
| `convert_file` | read | Convert one file the signed-in user can open to PDF (Office documents, OpenDocument, RTF, email, Markdown, HTML, TIFF, Loop and whiteboard files) or to HTML… |
| `copilot_retrieve` | read | Ask Microsoft 365 Copilot retrieval for text extracts relevant to a one-sentence question, from SharePoint (the default) or your OneDrive, trimmed to what… |
| `copy_item` | write · destructive | Start copying a file or folder (with its contents) into target_parent_id, in the same drive or target_drive_id, optionally as new_name. |
| `copy_message` | write · additive | Copy one message in your own mailbox into `destination` (a well-known folder name or a folder id). |
| `copy_page_to_section` | write · additive | Copy one OneNote page into another section of the same owner's notebooks. |
| `create_calendar` | write · additive | Create a calendar in your own mailbox, with an optional colour. |
| `create_chat` | write · additive · reaches others | Create a Teams chat with you in it: `oneOnOne` with exactly one other person, or `group` with at least two and an optional `topic`. |
| `create_contact` | write · additive | Create an Outlook contact in the default Contacts folder, or in folder_id. |
| `create_contact_folder` | write · additive | Create an Outlook contact folder, directly under the default Contacts folder or inside parent_folder_id. |
| `create_draft` | write · additive | Save a draft in your Drafts folder (a configured delegate: the principal's). |
| `create_event` | write · additive · reaches others | Create an event in your calendar (a configured delegate: the principal's); the calendar's owner is the organiser and invitations go out in the… |
| `create_folder` | write · additive | Create a folder in the signed-in user's own OneDrive (omit drive_id) or a document library (drive_id), in the root or in parent_id. |
| `create_inbox_rule` | write · destructive | Create an Inbox rule in your own mailbox, never the principal's. |
| `create_list_item` | write · additive | Add an item to a SharePoint list the signed-in user may edit, with their own access: fields maps each column's internal name (Title, Status, Due_x0020_Date)… |
| `create_mail_folder` | write · additive | Create a mail folder in your own mailbox, at the top or under `parent` (a well-known folder name such as inbox or archive, or a folder id from… |
| `create_master_category` | write · additive | Add a category to your own Outlook category list, never the principal's, with a colour (a name such as red or darkblue, preset0..preset24, or none). |
| `create_notebook` | write · additive | Create a notebook in your own OneNote, or a team's (group_id) or site's (site_id): a name up to 128 characters, none of ? |
| `create_online_meeting` | write · additive | Create a standalone Teams online meeting in your own account and return its join link, join id and meeting id. |
| `create_page` | write · additive | Create a page in a OneNote section, from a plain-text title and body: each line of the body becomes a paragraph, and any markup is escaped and shown as… |
| `create_plan` | write · additive | Create a Planner plan in a Microsoft 365 group the signed-in user is a member of (group_id: the group's object id). |
| `create_planner_bucket` | write · additive | Add a bucket (a column) to a Planner plan the signed-in user belongs to. |
| `create_planner_task` | write · additive · reaches others | Create a task in a Planner plan the signed-in user belongs to: title, optional bucket, due (RFC 3339 with an offset, or a date sent as 12:00 UTC) and… |
| `create_reply_all_draft` | write · additive | Save a reply to the sender and every recipient of one message in your mailbox (a configured delegate: the principal's) as a draft in that mailbox,… |
| `create_reply_draft` | write · additive | Save a reply to the sender of one message in your mailbox (a configured delegate: the principal's) as a draft in that mailbox, with the quoted… |
| `create_section` | write · additive | Create a section in one OneNote notebook (notebook_id) or section groups (section_group_id): a name up to 50 characters, none of ? |
| `create_section_group` | write · additive | Create a section group in one OneNote notebook (notebook_id) or inside a section group (section_group_id): a name up to 50 characters, none of ? |
| `create_sharing_link` | write · additive · reaches others | Create a sharing link to a file or folder: type view or edit; scope organization (anyone signed in to this tenant who has the link) or users (only people… |
| `create_site_page` | write · additive | Draft a new SharePoint site page with the signed-in user's own access, from plain text only: sections (oneColumn, twoColumns, threeColumns,… |
| `create_task` | write · additive | Create a task in one of the signed-in user's own To Do lists, on every mount: there is no route to anybody else's. |
| `create_task_list` | write · additive | Create a list in the signed-in user's own Microsoft To Do, on every mount: there is no route to anybody else's. |
| `create_workbook_table` | write · additive | Turn a range of an Excel worksheet into a table (has_headers: whether its first row holds the column names). |
| `delete_calendar` | write · destructive | Delete one of your own calendars and every event in it. |
| `delete_channel_message` | write · destructive · reaches others | Delete one of your own messages, a thread root or, with `reply_id`, a reply, in a channel of a team you have joined (Graph's softDelete: the message shows… |
| `delete_chat_message` | write · destructive · reaches others | Delete one of your own messages in a Teams chat you are in (Graph's softDelete: it shows as deleted and undelete_chat_message can restore it). |
| `delete_checklist_item` | write · destructive | Delete one step from a task's checklist in the signed-in user's own Microsoft To Do. |
| `delete_contact` | write · destructive | Delete an Outlook contact. |
| `delete_contact_folder` | write · destructive | Delete an Outlook contact folder and **every contact in it**; needs contacts_deleted_too: true. |
| `delete_draft` | write · destructive | Delete a draft the draft tools wrote from your Drafts (a configured delegate: the principal's). |
| `delete_event` | write · destructive · reaches others | Delete an event from your calendar (a configured delegate: the principal's) that its owner organises. |
| `delete_focused_inbox_override` | write · destructive | Remove one override from your own Focused Inbox, never the principal's; mail from that sender is classified automatically again. |
| `delete_inbox_rule` | write · destructive | Delete one of your own Inbox rules, never the principal's. |
| `delete_item` | write · destructive | Delete a file or folder (with everything in it) from the signed-in user's own OneDrive or a document library. |
| `delete_linked_resource` | write · destructive | Remove one linked resource from a task in the signed-in user's own Microsoft To Do. |
| `delete_list_item` | write · destructive | Delete one SharePoint list item, with the signed-in user's own access. |
| `delete_mail_folder` | write · destructive | Delete one of your own mail folders; it and everything in it go to Deleted Items. |
| `delete_master_category` | write · destructive | Remove a category from your own Outlook category list, never the principal's. |
| `delete_page` | write · destructive | Delete one OneNote page, your own or a team's or site's. |
| `delete_planner_bucket` | write · destructive | Delete a Planner bucket, for everyone in the plan. |
| `delete_planner_task` | write · destructive | Delete one Planner task, for everyone in its plan. |
| `delete_site_page` | write · destructive | Delete a SharePoint site page. |
| `delete_task` | write · destructive | Delete a task from one of the signed-in user's own To Do lists. |
| `delete_task_attachment` | write · destructive | Remove one file attached to one of the signed-in user's own To Do tasks. |
| `discard_checkout` | write · destructive | Discard the signed-in user's checkout of a file: the changes made while it was checked out are thrown away and the file is released. |
| `dismiss_reminder` | write · additive | Dismiss the reminder of one event. |
| `download_attachment` | read | Download one attachment by id, or read its text with `as_text`. |
| `edit_channel_message` | write · destructive · reaches others | Replace the text of one of your own messages, a thread root or, with `reply_id`, a reply, in a channel of a team you have joined. |
| `edit_chat_message` | write · destructive · reaches others | Replace the text of one of your own messages in a Teams chat you are in. |
| `filter_workbook_table` | write · additive | Filter an Excel table so only matching rows show: either `values` (a cell equal to one of them) or `criterion1` (a comparison such as >50, =Done, <>Closed)… |
| `find_meeting_times` | read | Suggest meeting times when the organiser (the signed-in user, or the principal for a configured delegate) and the named attendees are free, ranked by… |
| `find_online_meeting` | read | Find the Teams online meeting behind a join link, such as the onlineMeeting joinUrl get_event returns, among the meetings the signed-in user organised or… |
| `find_people` | read | Find people in the signed-in user's own relevant-people list (/me/people): colleagues and correspondents Microsoft ranks by how much this user works and… |
| `flag_message` | write · additive | Set a message's follow-up flag: `flagged` (optionally with a start and due time in time_zone), `complete`, or `notFlagged` to… |
| `follow_item` | write · additive | Follow a file for the signed-in user, adding it to their followed files (list_followed_items, and Office's Favorites). |
| `forward_event` | write · additive · reaches others | Forward a meeting's invitation to 1 to 20 new recipients (bare email addresses), with an optional plain-text `comment`. |
| `forward_message` | write · additive · reaches others | Forward one message in your own mailbox, as you, to the bare addresses in `to` (at most 100), with an optional text `comment` above it. |
| `forward_on_behalf` | write · additive · reaches others | Forward one message in the principal's mailbox to the bare addresses in `to`, from the principal with you as sender. |
| `get_attendance_report` | read | Read one attendance report of a meeting the signed-in user organised or was invited to: the report under `report`, and its attendance records under `items`,… |
| `get_channel` | read | Read one channel's settings in a team you have joined: id, displayName, description, membershipType, createdAt and webUrl. |
| `get_contact` | read | Read one Outlook contact by id: names, company, job title, office, email addresses, phone numbers, postal addresses and the notes kept on it (capped at… |
| `get_contact_photo` | read | Return an Outlook contact's photo as an image. |
| `get_draft` | read | Read one draft by id, split at the quoted history. |
| `get_event` | read | Read one Outlook calendar event by id, preserving Graph's occurrence identity, originalStart, recurrence, attendees, cancellation, response and validated… |
| `get_group` | read | Return one group by its directory object id: name, description, mail, kind (Microsoft 365, security, distribution), visibility and when it was created. |
| `get_mail_tips` | read | Get mail tips for up to 20 recipient addresses before writing to them: automatic replies (out of office) with their schedule, a full mailbox, delivery… |
| `get_mailbox_settings` | read | Read the signed-in user's own mailbox settings, on every mount: there is no route to anybody else's. |
| `get_meeting_ai_insight` | read | Read one set of Copilot AI insights for a meeting the signed-in user organised or was invited to: meeting notes with subpoints, action items with their… |
| `get_meeting_transcript` | read | Read one meeting transcript as plain text, one line per utterance as `[hh:mm:ss] Speaker: words`, converted from Microsoft's WebVTT. |
| `get_message` | read | Read one Outlook message by id, including a sandboxed body. |
| `get_message_hosted_content` | read | Read an image (or other hosted content) pasted into a Teams chat or channel message: give `chat_id`, or `team_id` and `channel_id` (a team you joined), the… |
| `get_my_presence` | read | Read your own Teams presence: availability, activity, your status message and its expiry, and whether Teams shows you out of office (with its message). |
| `get_my_settings` | read | Read the signed-in user's own account settings: whether their activity contributes to content discovery (what colleagues see as trending), whether the… |
| `get_onenote_operation` | read | Read the status of a OneNote operation the signed-in user started (pass the same group_id or site_id as the copy), such as a copy_page_to_section:… |
| `get_online_meeting` | read | Read one Teams online meeting the signed-in user organised or was invited to, by its online meeting id: subject, times, join link and join id, chat thread… |
| `get_org_contact` | read | Return one organisational contact by its directory object id: name, mail, company, department, job title and phones. |
| `get_organization` | read | Return the signed-in user's organisation: tenant id, name, verified domains, country, preferred language, tenant type and creation date. |
| `get_page_content` | read | Read one OneNote page as plain text, reduced from its HTML. |
| `get_people_settings` | read | Return the tenant's people settings (/admin/people): the extra properties the profile card shows and whether pronouns are on. |
| `get_plan_categories` | read | Read the category labels of a Planner plan (category1 to category25, e.g. category3 = "Blocked"), so the categories on its tasks can be read by name. |
| `get_planner_task` | read | Read one Planner task with the signed-in user's own access: title, plan, bucket, progress, priority, dates and assignee ids, plus its description (capped at… |
| `get_presence` | read | Read the Teams presence of up to 50 people in your organisation: availability, activity, status message and out-of-office, which everybody in the… |
| `get_profile_photo` | read | Return a profile photo as an image: the signed-in user's own by default, or a directory user's by object id or user principal name. |
| `get_reminders` | read | List the reminders that fire for events between `start` and `end`: each event's id, subject, start, end, location and when its reminder fires, all times in UTC. |
| `get_schedule` | read | Read free/busy for up to 20 people, distribution lists or rooms between a local `start` and `end` in `time_zone`. |
| `get_task` | read | Read one task from the signed-in user's own To Do: title, status, importance, due, reminder, start and completion times, categories and the body (HTML… |
| `get_unread_summary` | read | Count unread messages in Inbox and return the newest few. |
| `get_user` | read | Return one user's directory profile by object id or user principal name: name, mail, UPN, job title, department, office, company, business and mobile phone,… |
| `get_work_plan` | read | Read your work plan for a range of days (at most 62): each occurrence's start and end, whether it is office, remote or time off, and a time-off subject. |
| `get_workbook_chart_image` | read | Render one chart of an Excel worksheet as a PNG image (width 100 to 1600, height 100 to 1200 pixels, fitted). |
| `get_workbook_range` | read | Read one range of an Excel worksheet, at most 5,000 cells: `cells` is the range's displayed text as tab-separated lines, one per row, wrapped as… |
| `hide_chat` | write · additive | Hide one of your own Teams chats from your chat list, for you only. |
| `invite_to_item` | write · additive · reaches others | Grant people access to a file or folder and **email each of them an invitation** from the signed-in user: recipients (bare addresses, at most 20; an address… |
| `list_associated_teams` | read | List the teams you are associated with: every team you are a direct member of, and the host team of every shared channel you are a member of, which… |
| `list_attachments` | read | List the attachments on one Outlook message, without downloading them. |
| `list_attendance_reports` | read | List the attendance reports of one online meeting the signed-in user organised or was invited to: one per time the meeting ran, with start, end and… |
| `list_calendar_shares` | read | List who can see your primary calendar and with which role (freeBusyRead, limitedRead, read, write, or a delegate role). |
| `list_calendars` | read | List Outlook calendars for the signed-in user, one page at a time. |
| `list_channel_members` | read | List the members of one channel in a team you have joined: membershipId, displayName, userId, email, roles and tenantId. |
| `list_channel_messages` | read | List the thread ROOTS in one Teams channel, one page at a time. |
| `list_channel_replies` | read | Read the replies under one Teams channel thread root, one page at a time. |
| `list_channels` | read | List the channels of one team that the signed-in user is authorised to see. |
| `list_chat_members` | read | List the members of one Teams chat you are in: membershipId, displayName, userId, email, roles, tenantId and how much history each can see. |
| `list_chat_messages` | read | Read messages in one Teams chat, newest last-modified first, one page at a time. |
| `list_chats` | read | List every Teams chat the signed-in user can see through /me/chats — one-to-one, group and meeting chats, read and unread alike — one page at a time. |
| `list_checklist_items` | read | List the checklist (the sub-steps) of one task in the signed-in user's own Microsoft To Do, one page at a time: each step's text, whether it is ticked, and… |
| `list_contact_changes` | read | Read the changes in one Outlook contact folder with Graph's delta. |
| `list_contact_folders` | read | List the Outlook contact folders under the default Contacts folder, one page at a time; the default folder itself is what list_contacts reads without folder_id. |
| `list_contacts` | read | List Outlook contacts, one page at a time, from the default Contacts folder or from one folder_id. |
| `list_drafts` | read | List messages in the Outlook Drafts folder, most recently changed first. |
| `list_event_attachments` | read | List the attachments on one calendar event: name, content type, size, whether it is inline, and `kind` (file, item for an attached message or event,… |
| `list_event_changes` | read | Read the events of the default calendar in a `start`..`end` window, then what changed in that window since. |
| `list_event_instances` | read | List the occurrences and exceptions of one recurring event between `start` and `end`, one page at a time, each with its own id, start, end, type and… |
| `list_events` | read | List the signed-in user's default-calendar occurrences, exceptions and single events overlapping a window, one page at a time. |
| `list_focused_inbox_overrides` | read | List your own Focused Inbox overrides, never the principal's: the senders whose mail always goes to Focused or to Other. |
| `list_followed_items` | read | The files the signed-in user follows, in OneDrive and SharePoint, with each one's id (for unfollow_item), name, webUrl and where it lives. |
| `list_group_members` | read | List a group's direct members (users, groups, organisational contacts, devices) with each one's kind, name, mail and UPN. |
| `list_group_settings` | read | List the tenant-wide group settings (/groupSettings): each settings object's name, template and name/value pairs, such as who may create groups or the guest… |
| `list_inbox_rules` | read | List your own Inbox rules, never the principal's, in Outlook's order: name, sequence, whether enabled or in error, and their conditions, exceptions and… |
| `list_item_permissions` | read | List who has access to a file or folder: each permission's roles, its sharing link (type, scope, webUrl) or the person or group it was granted to, a pending… |
| `list_joined_teams` | read | List the Teams the signed-in user has joined, from /me/joinedTeams. |
| `list_linked_resources` | read | List the linked resources of one task in the signed-in user's own Microsoft To Do, one page at a time: the links back to what the task came from (a mail, a… |
| `list_mail_folders` | read | List Outlook mail folders, including Inbox, Drafts, Sent, and custom folders, one page at a time. |
| `list_master_categories` | read | List your own Outlook category list, never the principal's: each category's id, name and colour. |
| `list_meeting_ai_insights` | read | List the Copilot AI insights of one online meeting the signed-in user organised or was invited to: ids and times only; read one with get_meeting_ai_insight. |
| `list_meeting_recordings` | read | List the recordings of one online meeting the signed-in user organised or was invited to: metadata only, with the duration. |
| `list_meeting_transcripts` | read | List the transcripts of one online meeting the signed-in user organised or was invited to: ids, times and the call id, never the text (read it with… |
| `list_message_changes` | read | Read what changed in one mail folder. |
| `list_messages` | read | List recent Outlook messages, newest first. |
| `list_my_devices` | read | List the devices registered to or owned by the signed-in user in the directory (name, operating system and version, trust type, whether managed and… |
| `list_my_direct_reports` | read | List the people who report directly to the signed-in user in the directory, with name, mail, job title and department, up to 100. |
| `list_my_groups` | read | List the groups the signed-in user is a direct member of (/me/memberOf, groups only), with each group's id, mail, kind and visibility. |
| `list_my_licenses` | read | List the licences assigned to the signed-in user (SKU names and each service plan with its provisioning status), for example to see whether Copilot, Teams… |
| `list_my_planner_tasks` | read | List the Planner tasks assigned to the signed-in user, across every plan, one page at a time: title, plan, bucket, progress, priority, due date and assignees. |
| `list_my_plans` | read | List the Planner plans shared with the signed-in user, one page at a time: id, title, and the group that owns each. |
| `list_notebook_sections` | read | List the sections of one OneNote notebook (notebook_id), or of one section group (section_group_id), one page at a time. |
| `list_notebooks` | read | List OneNote notebooks, one page at a time: your own (including notebooks shared with you: isShared, userRole), or a team's with group_id, or a SharePoint… |
| `list_pinned_messages` | read | List the pinned messages of one Teams chat you are in, each with the message itself: id, sender, createdAt, body and attachments. |
| `list_plan_buckets` | read | List the buckets (columns) of one Planner plan the signed-in user belongs to, one page at a time. |
| `list_plan_tasks` | read | List every task in one Planner plan the signed-in user belongs to, one page at a time, whoever it is assigned to. |
| `list_recent_meeting_transcripts` | read | List the transcripts of your recent Teams meetings in one call: walks your own default calendar over a window (default the last 14 days, at most 62),… |
| `list_room_lists` | read | List the tenant's room lists (usually one per building), one page at a time: each one's name and `emailAddress`, which list_rooms takes as room_list. |
| `list_rooms` | read | List the tenant's rooms, or with `room_list` (a room list's emailAddress from list_room_lists) only that list's rooms, one page at a time: each room's name,… |
| `list_section_groups` | read | List OneNote section groups, your own or a team's (group_id) or site's (site_id): those of one notebook (notebook_id), those inside one section group… |
| `list_section_pages` | read | List the pages of one OneNote section, one page of results at a time, most recently changed first: title, created and changed times. |
| `list_supported_languages` | read | List the languages Outlook supports for the signed-in user, as `locale` (the value to pass to a language argument, such as en-GB) and `displayName`. |
| `list_supported_time_zones` | read | List the time zones Outlook supports for the signed-in user, as `alias` (the value to pass to a time_zone argument) and `displayName`. |
| `list_task_attachments` | read | List the files attached to one of the signed-in user's own To Do tasks, one page at a time: id, name, type, size and when it changed; the bytes are not… |
| `list_task_changes` | read | Read what changed in one of the signed-in user's own To Do lists. |
| `list_task_lists` | read | List the signed-in user's own Microsoft To Do task lists, one page at a time, including shared lists the user belongs to (isShared, isOwner). |
| `list_tasks` | read | List the tasks in one of the signed-in user's own To Do lists, one page at a time. |
| `list_team_members` | read | List the members of one team you have joined: membershipId, displayName, userId, email, roles and tenantId. |
| `list_tenants` | read | List the tenants the file, SharePoint, Teams, Planner and OneNote tools can work in: home, and each configured guest tenant with its alias, directory id,… |
| `list_workbook_charts` | read | List the charts on one worksheet of an Excel workbook: id, name and size. |
| `list_workbook_names` | read | List an Excel workbook's named items (named ranges and constants such as Revenue_FY26): name, type, what it refers to (e.g. =Sheet1!$B$2:$B$13, which… |
| `list_workbook_tables` | read | List an Excel workbook's tables: id, name, whether it shows a header row, and its style. |
| `list_worksheets` | read | List an Excel workbook's worksheets: id, name, position and visibility. |
| `mark_chat_read` | write · additive | Mark one of your own Teams chats as read up to now, for you only. |
| `mark_chat_unread` | write · additive | Mark one of your own Teams chats as unread, for you only: the last message, or with `unread_after` (an RFC 3339 instant) every message after it. |
| `move_item` | write · additive | Move a file or folder into another folder of the same drive (new_parent_id), optionally renaming it (new_name). |
| `move_mail_folder` | write · additive | Move one of your own mail folders, with everything in it, under `destination` (a well-known folder name or a folder id). |
| `move_message` | write · destructive | Move one message to another folder: `inbox`, `archive`, `deleteditems`, `junkemail`, or a folder id from list_mail_folders. |
| `open_workbook_session` | write · additive | Open a workbook session on an Excel file and get back a `session` handle to pass to the other workbook tools for this same file. |
| `pin_chat_message` | write · additive · reaches others | Pin one message in one of your own Teams chats. |
| `promote_page_to_news` | write · destructive · reaches others | Turn a SharePoint site page into a news post. |
| `publish_site_page` | write · additive · reaches others | Publish a SharePoint site page, making its current version visible to everyone who can read the site; a news post then appears in the site's and readers'… |
| `remove_chat_member` | write · destructive · reaches others | Remove one member from a group chat you are in, as yourself. |
| `remove_item_permission` | write · destructive · reaches others | Revoke one sharing permission on a file or folder: a person's access or a sharing link stops working for everyone who used it. |
| `remove_reaction` | write · destructive · reaches others | Remove your own reaction (one emoji) from one message: in one of your own chats (`chat_id`), or in a channel of a team you have joined (`team_id` and… |
| `rename_chat` | write · destructive · reaches others | Rename a Teams group chat you are in: at most 250 characters, no `:`. |
| `rename_item` | write · additive | Rename a file or folder in place. |
| `rename_mail_folder` | write · additive | Rename one of your own mail folders. |
| `reply_all_on_behalf` | write · additive · reaches others | Reply to the sender and every recipient of one message in the principal's mailbox, from the principal with you as sender. |
| `reply_all_to_message` | write · additive · reaches others | Reply to the sender and every recipient of one message in your own mailbox, as you. |
| `reply_on_behalf` | write · additive · reaches others | Reply to the sender of one message in the principal's mailbox, from the principal with you as sender. |
| `reply_to_channel_message` | write · additive · reaches others | Reply to a thread in a channel of a team you have joined, as yourself. |
| `reply_to_message` | write · additive · reaches others | Reply to the sender of one message in your own mailbox, as you. |
| `respond_to_event` | write · additive · reaches others | Answer a meeting invitation: accept, tentatively accept or decline it. |
| `restore_file_version` | write · additive | Make an earlier version of a file the current one (Graph's restoreVersion), in the signed-in user's own OneDrive (omit drive_id) or a library. |
| `revoke_calendar_share` | write · destructive · reaches others | Revoke one share of your primary calendar (from list_calendar_shares); the person loses that access at once. |
| `search_calendar` | read | Search your own Outlook calendar with Microsoft Search: each hit has the event id, subject, start, end, whether it is all day and a summary. |
| `search_files` | read | Search OneDrive and SharePoint with Microsoft Search, across everything you can open: `kind` files (the default: files and folders), listItems or sites. |
| `search_groups` | read | Search the tenant's groups (Microsoft 365, security and distribution) by name or description, with each group's id, mail, kind and visibility. |
| `search_messages` | read | Full-text search across the mailbox via Microsoft Graph $search. |
| `search_org_contacts` | read | Search the organisation's contacts (external people an administrator added to the tenant directory, not the signed-in user's own Outlook contacts) by name… |
| `search_teams_messages` | read | Search your own Teams chat and channel messages with Microsoft Search, ranked by relevance: each hit has the message id, chatId, sender, createdAt, a… |
| `search_users` | read | Search the tenant's users by name, address or user principal name, and return each one's directory profile summary (name, mail, UPN, job title, department,… |
| `send_channel_message` | write · additive · reaches others | Post a new message to a channel in a team you have joined, as yourself. |
| `send_chat_message` | write · additive · reaches others | Post a message to one Teams chat you are a member of, as yourself. |
| `send_draft` | write · additive · reaches others | Send one draft from your own Drafts, as it stands. |
| `send_mail` | write · additive · reaches others | Send a new mail from your own mailbox, as you, to the bare addresses in to, cc and bcc (at least one, at most 100). |
| `send_mail_on_behalf` | write · additive · reaches others | Send a new mail from the principal's mailbox on the principal's behalf: From is the principal, Sender is you. |
| `set_automatic_replies` | write · destructive · reaches others | Turn the signed-in user's own automatic replies (out of office) off, on, or on for a scheduled window, and set their text; on every mount it is your own… |
| `set_contact_photo` | write · destructive | Replace an Outlook contact's photo with a JPEG or PNG image given as base64, at most 4 MB decoded. |
| `set_focused_inbox_override` | write · destructive | Always deliver mail from one sender to Focused or to Other in your own Focused Inbox, never the principal's. |
| `set_message_categories` | write · destructive | Replace one message's categories with the list given; an empty list clears them. |
| `set_message_read` | write · additive | Mark one message read or unread. |
| `set_my_photo` | write · destructive · reaches others | Replace the signed-in user's own profile photo, which everybody in the organisation sees in Outlook, Teams and the directory, with a JPEG or PNG image given… |
| `set_my_presence` | write · destructive · reaches others | Set your own Teams presence, which the whole organisation sees: Available, Busy, DoNotDisturb, BeRightBack, Away or Offline (appear offline), optionally… |
| `set_reaction` | write · additive · reaches others | React to one message as yourself with one emoji: a message in one of your own chats (`chat_id`), or a message or reply in a channel of a team you have… |
| `set_status_message` | write · destructive · reaches others | Set your own Teams status message, which the whole organisation sees: plain text, at most 280 characters, optionally lapsing at `expires_at` (a local… |
| `set_work_plan` | write · additive | Add a weekly pattern to your work plan: on `days`, from start_time to end_time in time_zone, you work in the office or remotely, from start_date with no end. |
| `share_calendar` | write · additive · reaches others | Share your primary calendar with one person, who keeps that access until it is revoked: role freeBusyRead, limitedRead, read, write,… |
| `sharepoint_drive_delta` | read | Enumerate every item in one drive, then read what changed since. |
| `sharepoint_get_drive` | read | Return one drive (a document library or a OneDrive) by its id, for a drive known from an earlier inventory. |
| `sharepoint_get_file_preview` | read | Get a short-lived link that shows one file in Microsoft's viewer (an embeddable preview), for the signed-in user's own OneDrive (omit drive_id) or a library. |
| `sharepoint_get_item` | read | Return one file or folder's metadata by item id or by its path inside the drive: id, name, kind, size, hashes, parentPath, both drive and file-system dates,… |
| `sharepoint_get_item_analytics` | read | How often one file was accessed: `allTime` (the default) or `lastSevenDays`, as Graph's item analytics report it: action count (views) and distinct actor count. |
| `sharepoint_get_list` | read | Read one SharePoint list: its name, template and webUrl, and every column with its internal `name` (what sharepoint_list_list_items filters on and… |
| `sharepoint_get_list_item` | read | Read one item of a SharePoint list with every column value, its webUrl, content type, and who created and last changed it when. |
| `sharepoint_get_my_onedrive` | read | Return the signed-in user's own OneDrive: its drive id, owner, createdAt and webUrl, in the tenant that issued the token. |
| `sharepoint_get_page` | read | Read one SharePoint site page or news post: title, description, webUrl, layout, news and publishing state, and its canvas section by section, with each text… |
| `sharepoint_get_sensitivity_labels` | read | The sensitivity labels assigned to one file (Graph's extractSensitivityLabels): each label's id, how it was assigned (standard, privileged, auto) and its… |
| `sharepoint_get_site` | read | Return one SharePoint site by its id or by its own address (https://<tenant>.sharepoint.com/sites/<name>), which reaches a site that search does not return. |
| `sharepoint_get_thumbnails` | read | The sizes of one file's thumbnails and, as an embedded image resource next to the metadata (never in text), the thumbnail of the size asked for: small,… |
| `sharepoint_list_drives` | read | List the document libraries (drives) of one SharePoint site the signed-in user can see. |
| `sharepoint_list_followed_sites` | read | List the SharePoint sites the signed-in user follows, a discovery source beside search. |
| `sharepoint_list_item_versions` | read | List the versions SharePoint still holds for one list item, newest first: version label, when, who, and the column values of that version. |
| `sharepoint_list_items` | read | List the files and folders directly inside one folder of a drive (the root when folder_id is omitted) that the signed-in user can see, with id, name, kind,… |
| `sharepoint_list_items_delta` | read | Enumerate every item in one SharePoint list, then read what changed since. |
| `sharepoint_list_list_items` | read | Read the items of one SharePoint list with their column values, optionally filtered (all conditions must hold; op eq, ne, gt, ge, lt, le or startswith on a… |
| `sharepoint_list_lists` | read | List the lists and libraries of one SharePoint site the signed-in user can see, with each list's id, template (genericList, documentLibrary, events…) and… |
| `sharepoint_list_pages` | read | List the site pages of one SharePoint site (news posts included, or only them with news_only), newest change first as Graph returns them: title,… |
| `sharepoint_list_subsites` | read | List the direct subsites of one SharePoint site that the signed-in user can see, so nested sites of an old site are found by walking down rather than only… |
| `sharepoint_list_versions` | read | List the versions Graph still holds for one file, newest first, as metadata: version id, lastModifiedAt, lastModifiedBy and size. |
| `sharepoint_read_file` | read | Read one file the signed-in user can open: its metadata and its content, up to 8 MiB. |
| `sharepoint_reconcile` | read | Check whether files somebody expects to exist are in up to three drives: for each of up to ten candidates, look up its expected path exactly and search each… |
| `sharepoint_search_drive` | read | Search one drive with Microsoft's index, across names, metadata and content. |
| `sharepoint_search_sites` | read | Search SharePoint sites the signed-in user can see by name or description. |
| `snooze_reminder` | write · additive | Postpone the reminder of one event until a local time `until` in `time_zone`. |
| `sort_workbook_table` | write · additive | Sort an Excel table's rows in place by up to 8 columns (column_index counted from 0 at the table's first column; ascending unless ascending is false). |
| `start_upload_session` | write · additive | Start uploading a file larger than upload_file takes (up to 250 MiB) into the signed-in user's own OneDrive (omit drive_id) or a library, in the root or… |
| `teams_digest` | read | One call for a Teams briefing: every chat and channel with messages created after `since`, in the home tenant and the guest tenants (or the `tenants`… |
| `translate_exchange_ids` | read | Convert up to 100 Outlook item ids (messages, events, contacts) from one format to another: entryId and immutableEntryId (MAPI), ewsId (Exchange Web… |
| `undelete_channel_message` | write · additive · reaches others | Restore one of your own deleted messages, a thread root or, with `reply_id`, a reply, in a channel of a team you have joined (Graph's undoSoftDelete). |
| `undelete_chat_message` | write · additive · reaches others | Restore one of your own deleted messages in a Teams chat you are in (Graph's undoSoftDelete). |
| `unfollow_item` | write · additive | Stop following a file, by the id list_followed_items returned for it. |
| `unhide_chat` | write · additive | Show a hidden Teams chat in your own chat list again, for you only. |
| `unpin_chat_message` | write · destructive · reaches others | Remove one pin from one of your own Teams chats, for every member. |
| `update_calendar_share` | write · destructive · reaches others | Change the role of one share of your primary calendar (from list_calendar_shares). |
| `update_channel` | write · destructive · reaches others | Rename a channel or change its description, in a team you have joined. |
| `update_checklist_item` | write · destructive | Change one step of a task's checklist in the signed-in user's own Microsoft To Do: its text, or whether it is ticked. |
| `update_contact` | write · destructive | Change an Outlook contact. |
| `update_draft` | write · destructive | Replace your text in a draft the draft tools wrote in your Drafts (a configured delegate: the principal's), keeping the quoted original below it byte… |
| `update_event` | write · destructive · reaches others | Change an event in your calendar (a configured delegate: the principal's) that its owner organises. |
| `update_inbox_rule` | write · destructive | Change one of your own Inbox rules, never the principal's: only the fields given change, and a conditions, actions or exceptions object given replaces that… |
| `update_item_permission` | write · destructive · reaches others | Change what one sharing permission on a file or folder allows: role read or write. |
| `update_list_item` | write · destructive | Change fields of one SharePoint list item, with the signed-in user's own access: fields maps internal names to text, a number, true/false or null; the… |
| `update_mailbox_settings` | write · destructive | Change the signed-in user's own mailbox settings, on every mount: there is no route to anybody else's. |
| `update_my_profile` | write · destructive · reaches others | Change one field of the signed-in user's own profile card, which everybody in the organisation sees: aboutMe or mySite (give `text`; mySite must be an https… |
| `update_online_meeting` | write · destructive | Change the options of a Teams meeting you organised: record_automatically, allow_recording, allow_transcription, lobby_bypass (organizer, organization,… |
| `update_plan_categories` | write · destructive | Set or clear category labels of a Planner plan: categories maps category1 to category25 (or 1 to 25) to a label, or null to clear it; the others stay. |
| `update_planner_bucket` | write · destructive | Rename a Planner bucket. |
| `update_planner_task` | write · destructive | Change one Planner task the signed-in user can see: title, due (or clear_due), percent_complete (100 completes it), bucket_id (a bucket of the same plan)… |
| `update_planner_task_details` | write · destructive | Change a Planner task's details: replace its description (plain text), add checklist items by title, tick, untick or remove checklist items by id, and add… |
| `update_site_page` | write · destructive | Change a SharePoint site page's title, description or canvas. |
| `update_task` | write · destructive | Change a task in one of the signed-in user's own To Do lists. |
| `update_workbook_range` | write · destructive | Write cells of an Excel worksheet range (at most 5,000 cells): `values` (text, numbers, true/false, null leaves a cell unchanged), `formulas` and… |
| `upload_file` | write · destructive | Upload one new file, up to 4 MiB, into the signed-in user's own OneDrive (omit drive_id) or a document library they can edit (drive_id), in the drive root… |
| `upload_file_chunk` | write · destructive | Send one chunk of a file started with start_upload_session: offset (the nextOffset the last answer gave) and content_base64, exactly chunkBytes decoded… |
| `upload_session_status` | read | Where an upload started with start_upload_session stands: the byte ranges Graph still expects and the nextOffset to send from. |
| `whoami` | read | Return the signed-in Microsoft 365 mailbox identity from Graph /me. |

*Access* comes from each tool's MCP annotations (`readOnlyHint`, `destructiveHint`,
`idempotentHint`, `openWorldHint`), which are set on every tool.
Clients use them to decide what to confirm with you first. "Reaches others" means
the call reaches other people or changes what they can see: sending, posting,
invitations, sharing, presence and profile.

Clients that support [MCP Apps](https://modelcontextprotocol.io/extensions/apps/overview)
show mail as a list that opens messages in place, and events as a list or a
calendar. The views are static pages without network access; other clients get
the same result as text.

## Quick start

```sh
docker run --rm --platform linux/amd64 -p 3000:3000 --env-file .env ghcr.io/take-back-control/m365-mcp:latest
```

The image is built for `linux/amd64`. On an ARM machine (Apple Silicon,
Raspberry Pi) this needs a Docker that can emulate it, or
build your own with
`docker build -t m365-mcp https://github.com/take-back-control/m365-mcp.git`.
Then use the command above without `--platform linux/amd64` and with `m365-mcp`
as the image name.

Then add `https://<your-host>/mcp` as a remote MCP server in your client.

You first need an Entra app registration in your tenant: a public client with
`https://<your-host>/oauth/callback` as its only redirect URI and the delegated
Graph permissions for the families you switch on. The exact clicks are in
[`docs/setup.md`](docs/setup.md). Copy [`.env.example`](.env.example) to `.env`
and fill it in before you start the container. Running it behind a proxy or on
Kubernetes: [`docs/deployment.md`](docs/deployment.md).

## Connecting a client

| Client | How |
|---|---|
| Claude (web, desktop, mobile) | Customize → Connectors → Add → Add custom connector → `https://<your-host>/mcp` |
| ChatGPT | Plugins → + → Add custom MCP server → `https://<your-host>/mcp` (OAuth) |
| Claude Code | `claude mcp add --transport http m365 https://<your-host>/mcp` |
| Other | Any client that speaks MCP Streamable HTTP (Cursor and Grok desktop callbacks are built in) |

## Authentication

OAuth 2.1 with PKCE, through a same-origin proxy in front of your Microsoft
Entra tenant. A client finds the server's metadata from the 401 challenge
(RFC 9728), registers at `/register` (a dynamic client registration shim that
hands out the configured Entra client id; no client secret is issued), and
signs in through `/authorize`. Entra only ever sees one redirect URI,
`https://<your-host>/oauth/callback`; the proxy then returns the code to the
client's own callback.

Every bearer is bound to the home tenant (`tid` must equal
`M365_MCP_TENANT_ID`), and `M365_MCP_ALLOWED_SUBJECTS`, when set, limits who
may use it. Graph does the work with the user's own delegated permissions, so
nobody reaches more than their own access allows. Refresh and access tokens
the proxy relays, and guest-tenant tokens, are held **in memory only**; a
restart forgets them and clients refresh. The only thing written to disk is the
optional draft ledger in `M365_MCP_STATE_DIR` (which drafts the draft tools
wrote). Requested scopes are in `config.rs` (`*_SCOPES`); see
[`docs/setup.md`](docs/setup.md).

## Configuration

| Variable | Required | Default | Meaning |
|---|---|---|---|
| `M365_MCP_TENANT_ID` | yes | — | Directory (tenant) GUID. A domain, `common`, `organizations` or `consumers` is refused at boot. |
| `M365_MCP_CLIENT_ID` | yes, in practice | — | Entra Application (client) id. Unset: metadata serves, every bearer is refused, `/authorize` 503, `/register` 404. |
| `M365_MCP_RESOURCE_URL` | yes, in practice | `http://127.0.0.1:3000` | Public origin of this server, no path. `/mcp` and `/oauth/callback` derive from it. |
| `M365_MCP_CLIENT_SECRET` | no | — | Only for a confidential Web registration. |
| `M365_MCP_DCR_CLIENT_ID` | no | `M365_MCP_CLIENT_ID` | Client id the `/register` shim hands out. |
| `M365_MCP_ALLOWED_SUBJECTS` | with delegate mode | everyone in the tenant | Comma-separated people allowed to use the server: user principal name, email address or subject id. Delegate mode needs it, and every address in `M365_MCP_DELEGATE_ACTORS` must be on it. |
| `M365_MCP_READ_ONLY` | no | `false` | `true` offers only the tools that change nothing. Sign-in still asks for the permissions of the families that are on. |
| `M365_MCP_TOOLS` | no | all | Comma-separated tools to offer; `*` stands for any text, as in `list_*`. |
| `M365_MCP_DISABLED_TOOLS` | no | none | Comma-separated tools to switch off, also with `*`. Wins over the two settings above. A name that no family has stops startup. |
| `M365_MCP_BIND_ADDR` | no | `0.0.0.0:3000` | Listener. |
| `M365_MCP_ALLOWED_HOSTS` | no | host of the resource URL plus loopback | Extra `Host` values, comma-separated; added to the defaults. |
| `M365_MCP_ALLOWED_ORIGINS` | no | resource origin, loopback, claude.ai, cursor.com | Extra browser origins, comma-separated; added to the defaults. |
| `M365_MCP_OAUTH_REDIRECT_URIS` | no | built-in client callbacks | Extra exact client redirect URIs, comma-separated. |
| `M365_MCP_RATE_LIMIT_OAUTH_BURST` | no | `60` | Token-bucket size on `/authorize`, `/register`, `/token`. |
| `M365_MCP_RATE_LIMIT_OAUTH_REPLENISH_SECS` | no | `1` | Seconds per token refill. |
| `M365_MCP_DELEGATE_FOR` | no | — | Principal's address; turns on delegate mode. |
| `M365_MCP_DELEGATE_ACTORS` | with delegate mode | — | Comma-separated addresses allowed to act for the principal. |
| `M365_MCP_GUEST_TENANTS` | no | — | `alias=<tenant GUID>` pairs, comma-separated; see [`docs/tools.md`](docs/tools.md). |
| `M365_MCP_STATE_DIR` | no | memory only | Directory for the draft ledger. |
| `M365_MCP_LOG_FORMAT` | no | text | `json` for JSON log lines. |
| `RUST_LOG` | no | `m365_mcp=info,tower_http=info,axum=info,rmcp=warn,rmcp::service=error,info` | Log filter. |
| `M365_MCP_SHAREPOINT` | no | `off` | `read` adds the OneDrive and SharePoint read tools. |
| `M365_MCP_EVENT_RESPONSES` | no | `off` | `on` lets the owner mount answer meeting invitations in the signed-in user's own calendar. |
| `M365_MCP_CONTACTS` | no | `off` | Outlook contacts. |
| `M365_MCP_TASKS` | no | `off` | Microsoft To Do, checklists, links and attachments. |
| `M365_MCP_TEAMS_WRITE` | no | `off` | Teams writes and chat triage as the signed-in user. |
| `M365_MCP_MEETINGS` | no | `off` | Online meetings, transcripts, recordings, attendance, AI insights. |
| `M365_MCP_DIRECTORY` | no | `off` | Directory lookups. |
| `M365_MCP_MAILBOX_SETTINGS` | no | `off` | Own automatic replies, mailbox settings, inbox rules and categories. |
| `M365_MCP_SCHEDULING` | no | `off` | Free/busy, meeting times, event actions. |
| `M365_MCP_ROOMS` | no | `off` | Rooms and room lists. |
| `M365_MCP_MAIL_TRIAGE` | no | `off` | Mail triage. |
| `M365_MCP_SEARCH` | no | `off` | Microsoft Search and Copilot retrieval. |
| `M365_MCP_PRESENCE` | no | `off` | Presence and status message. |
| `M365_MCP_FILES_WRITE` | no | `off` | OneDrive writes, sharing, Excel and conversion. |
| `M365_MCP_SHAREPOINT_WRITE` | no | `off` | SharePoint list writes and site pages. |
| `M365_MCP_PLANNER` | no | `off` | Planner. |
| `M365_MCP_ONENOTE` | no | `off` | OneNote. |
| `M365_MCP_SELF_WRITES` | no | `off` | The signed-in user's own mail and calendar writes. |
| `M365_MCP_PROFILE` | no | `off` | The signed-in user's own profile. |

Family switches take `on` or `off` (`M365_MCP_SHAREPOINT`: `read` or `off`);
anything else refuses to boot. Consent a family's scopes on the app
registration **before** switching it on: one unconsented scope refuses every
sign-in.

A tool that is switched off is missing from the list and refused when called.

To check your settings without starting the server:

```sh
docker run --rm --platform linux/amd64 --env-file .env ghcr.io/take-back-control/m365-mcp:latest --check-config
```

## Security

- **Transport:** Streamable HTTP. `Host` and `Origin` are checked against allow-lists
  (`M365_MCP_ALLOWED_HOSTS`, `M365_MCP_ALLOWED_ORIGINS`); requests without `Origin`
  (non-browser clients) are accepted.
- **Logging:** the server's own request and rejection lines carry method, path,
  status and fixed reason codes only: never tokens, query strings, request
  bodies, message contents or personal data. Lines about a refused tool call,
  or a refused or unconfirmed Graph call, include the error message, which can
  quote the request, and the MCP SDK's WARN lines may include a rejected `Host` or `Origin` value.
  If you set `RUST_LOG`, keep `rmcp::service=error`: the SDK logs tool error
  texts, which can hold addresses, at WARN. Do not use `RUST_LOG=debug` in
  production: the SDK logs full tool results at debug level.
- **Untrusted content:** mail, chat and file text returned to the model is
  wrapped and marked untrusted, and a field cannot close its own wrapper.
- **Image:** distroless, non-root, digest-pinned base; every release image is scanned with
  Trivy before it is published.
- Report vulnerabilities privately: see [SECURITY.md](SECURITY.md).

## Operations

Health: `GET /health` (service, resource, tenant, which families are on, whether
Entra is configured). There is no metrics endpoint. Probes, ingress settings and
the live smoke test: [`docs/deployment.md`](docs/deployment.md).

## Compatibility

| | |
|---|---|
| MCP protocol | 2024-11-05 to 2025-11-25, negotiated via `initialize`; no 2026-07-28 or `server/discover` |
| SDK | rmcp 3 |
| Rust | 1.93 |

## Development

```sh
cargo fmt --all --check
cargo clippy --all-targets --all-features --locked -- -D warnings
cargo test --all-features --locked
```

CI runs these with Rust 1.93.0 and `RUSTFLAGS=-Dwarnings`. Engineering notes
for contributors and agents are in [`AGENTS.md`](AGENTS.md); OneDrive and
SharePoint notes in [`docs/sharepoint.md`](docs/sharepoint.md).

## License

MIT (SPDX: `MIT`) — Copyright (c) 2026 Julian Lindner, as in [LICENSE](LICENSE).
