# Tools in depth

| Tool | Notes |
|---|---|
| `whoami` | Graph `/me` |
| `list_mail_folders` | Inbox / Drafts / custom, one level at a time: `parent` lists a folder's subfolders; `complete` and `next_link` |
| `list_messages` | `folder=inbox` (default), `drafts`, `sentitems`, `all`, or a folder id; `conversation_id` lists one conversation; `note` gives the `skip` for the next page when more exist |
| `get_message` | sandboxed text body in windows of 40,000 characters (`text_offset`, `textNextOffset`), plus `links` (each `text`, `url`, `host`, `cloudFile`; at most 50, `linksTruncated`), because the text body drops link targets and a document shared as a cloud link is not an attachment |
| `search_messages` | Graph `$search` |
| `get_unread_summary` | Inbox unread count + newest |
| `list_drafts` | newest change first; each item adds `changeKey`, `lastModifiedDateTime`, `agentDraft`, `editedAfterAgentWrite` and `successorOf` (see Delegate mode, "Replaced drafts") |
| `get_draft` | one draft split at the quoted history: `replyHtml` / `replyText` (the draft's own text), `hasQuotedHistory`, a sandboxed `quotedPreview`, `changeKey`, `agentDraft`, `editedAfterAgentWrite`, `successorOf`, `lastAgentText`, `adoptedFrom`; refuses a non-draft |
| `list_calendars` / `list_events` | calendars / default-calendar occurrences, paged |
| `get_event` | occurrence identity, RSVP/cancellation, attendees, recurrence, invitation text and join link |
| `chats_unread_summary` | briefing: unread chats — one-to-one, group and meeting — one page |
| `list_chats` | every chat, read and unread, with its `members`, paged |
| `list_chat_messages` | one chat's messages, paged, optional `[start, end)` window |
| `list_joined_teams` | `/me/joinedTeams` only |
| `list_channels` | one team's channels |
| `list_channel_messages` | a channel's thread **roots** only |
| `list_channel_replies` | one root's replies, paged, optional `[start, end)` window |
| `teams_digest` | briefing: every chat and channel with new messages since `since`, across tenants, in one call, with a per-tenant resume cursor (see *Teams digest*) |

Each opt-in below adds its tools only when it is switched on, and the server's
own description names them only then: one sentence per family, and on the owner
mount one sentence saying which tools write.

## Answering invitations (opt-in, the owner mount's own-calendar write)

Off unless `M365_MCP_EVENT_RESPONSES=on` (values `on` or `off`; anything else
refuses to boot, and so does `on` together with delegate mode, which has its
own `respond_to_event`). On, it adds delegated `Calendars.ReadWrite`, and only
that, to the requested scopes, and one tool:

| Tool | Graph call |
|---|---|
| `respond_to_event` | `POST /me/calendar/events/{id}/accept` · `tentativelyAccept` · `decline` |

`Calendars.ReadWrite` is the least privileged permission Microsoft documents
for those three actions; there is no narrower one.

- `send_response` is required: true emails the organiser, false records the
  answer silently.
- `proposed_new_time` (`start`, `end`, local with no offset, and `time_zone`)
  suggests a different time. It is refused with `accept`, without
  `send_response: true`, and when the event says `allowNewTimeProposals:
  false`, matching the cases where Graph answers 400.
- Refused before any write: an event the signed-in user organises, a cancelled
  event, a series master without `apply_to_series: true`.
- The answer goes out **as the signed-in user**, from their own calendar; the
  tool takes no user argument. Sent once; a 5xx is an unknown outcome, not
  retried.
- It is `readOnlyHint: false`, which is what an MCP client's approval gate
  keys on. The server does not itself wait for
  anybody's approval.

Every connector on the endpoint lists the tool once it is on, the principal's own
claude.ai connectors included.

## OneDrive and SharePoint (opt-in, read-only)

Off unless `M365_MCP_SHAREPOINT=read`, which adds delegated `Sites.Read.All`,
and only that, to the requested scopes, and read-only tools. The file and drive
tools are below; the README also lists those for lists, list items, pages and
file metadata.

| Tool | Notes |
|---|---|
| `sharepoint_get_my_onedrive` | the signed-in user's own OneDrive |
| `sharepoint_search_sites` / `sharepoint_list_followed_sites` / `sharepoint_list_subsites` | discovery, paged; none is a listing of every site |
| `sharepoint_get_site` / `sharepoint_get_drive` | a **known** site (by id or address) or drive (by id) |
| `sharepoint_list_drives` / `sharepoint_list_items` | libraries of a site; one folder's children; paged |
| `sharepoint_get_item` | by id or by path, with provenance and hashes |
| `sharepoint_read_file` | bounded content, 8 MiB; text files and the extracted text of Word, Excel, PowerPoint, OpenDocument and PDF as wrapped text windows, else bytes: base64 up to 256 KiB, larger files in 512 KiB parts (`part`, `nextPart`); no `drive_id` reads the user's own OneDrive; PowerPoint text marks highlighted runs and yellow-filled shapes and cells `[highlighted]…[/highlighted]` |
| `sharepoint_list_versions` | version metadata, paged |
| `sharepoint_search_drive` | index search in one drive, paged; not an enumeration |
| `sharepoint_drive_delta` | full baseline of a drive, then changes via `delta_link` or `since`; `readable_only` lists just the files readable as text |
| `sharepoint_reconcile` | files somebody expects, against up to three drives |

**Nothing here proves what used to exist**, and every result says what it
covers. Consent order, the inventory procedure and what the tools cannot see
are in [`docs/sharepoint.md`](sharepoint.md).

## Contacts (opt-in, M365_MCP_CONTACTS=on)

Off unless `M365_MCP_CONTACTS=on`, which adds delegated `Contacts.ReadWrite`
to every sign-in, and on a delegate mount `Contacts.ReadWrite.Shared` too.
Contacts are mailbox-side data and route like mail and calendar: a configured
delegate actor reads and writes the **principal's** contacts (reads say so in
`mailboxOwner`/`readAs`; writes in `contactsOwner`/`actedBy`), and only that
actor may write there, never the principal signed in to the delegate mount.
Everybody else reads their own `/me`; on an owner mount the writes change the
signed-in user's own contacts. No tool takes a user, and none notifies anybody.

| Tool | Graph call | Notes |
|---|---|---|
| `list_contact_folders` | `GET {me}/contactFolders` | paged (`next_link`); folders directly under the default Contacts folder |
| `list_contacts` | `GET {me}/contacts` or `{me}/contactFolders/{id}/contacts`, `$top`, `$select` | paged; `email` adds `$filter=emailAddresses/any(a:a/address eq '…')`, the one filter Graph documents on contacts |
| `get_contact` | `GET {me}/contacts/{id}?$select=…` | notes (capped 20000 chars) and postal addresses |
| `create_contact` | `POST {me}/contacts` or `{me}/contactFolders/{id}/contacts` | write; needs a name, company or address |
| `update_contact` | `PATCH {me}/contacts/{id}` | write; only the fields given; a list given replaces the whole list |
| `delete_contact` | `DELETE {me}/contacts/{id}` | write |

`{me}` is `/me`, or `/users/{principal}` for a configured delegate actor.
Every name, company, note, phone number and address is wrapped as outsider
text; addresses are validated on the way in (refused) and out (dropped with
`suspicious`). There is no free-text search: Graph v1.0 documents no
`$search` on contacts. Writes are sent once; an unknown outcome says where to
look before retrying.

## Mailbox settings (opt-in, M365_MCP_MAILBOX_SETTINGS=on)

Off unless `M365_MCP_MAILBOX_SETTINGS=on`, which adds delegated
`MailboxSettings.ReadWrite`. **Always the signed-in user's own
`/me/mailboxSettings`**, on every mount, for any allowlisted user: Microsoft
documents no `.Shared` form of `MailboxSettings.*`, so a delegated token has no
route to another user's automatic replies or working hours, and a delegate
changes their own settings, never the principal's.

| Tool | Graph call | Notes |
|---|---|---|
| `get_mailbox_settings` | `GET /me/mailboxSettings` | automatic replies with `sendingNow` (null when the window is in another zone than UTC and starts or ends within 14 hours), working hours, time zone, language, formats, delegate meeting delivery, user purpose; reply texts wrapped |
| `set_automatic_replies` | `PATCH /me/mailboxSettings` | write, **open-world**: once on, replies go to whoever writes. `status` disabled/alwaysEnabled/scheduled; scheduled needs `start`, `end` (local, no offset) and `time_zone`; texts are plain text, escaped into HTML here; `external_audience` none/contactsOnly/all; `note` when an older text is now in use |
| `update_mailbox_settings` | `PATCH /me/mailboxSettings` | write; working days/hours/zone, mailbox time zone, locale, date and time formats, `delegate_meeting_messages` |

Only fields given are sent; a write answers with the settings Graph reports
after it, and a field Graph did not return is absent rather than `null`.

## To Do (opt-in, M365_MCP_TASKS=on)

Off unless `M365_MCP_TASKS=on`, which adds delegated `Tasks.ReadWrite`. **Always
the signed-in user's own `/me/todo`**, on an owner mount and on a delegate mount,
for any allowlisted user: Graph has no delegated route to another user's To Do,
so a delegate manages their own tasks, never the principal's.

| Tool | Graph call | Notes |
|---|---|---|
| `list_task_lists` | `GET /me/todo/lists` | paged |
| `list_tasks` | `GET /me/todo/lists/{id}/tasks`, `$top` | paged; `status` `open` sends `$filter=status ne 'completed'`, a single status `status eq '…'`; `due_before` is applied here to each page |
| `get_task` | `GET /me/todo/lists/{id}/tasks/{id}` | body as wrapped text, capped 20000 chars |
| `create_task_list` | `POST /me/todo/lists` | write |
| `create_task` | `POST /me/todo/lists/{id}/tasks` | write; `due` (date or local time) and `reminder_at` need `time_zone`; `recurrence` needs `due` |
| `update_task` | `PATCH /me/todo/lists/{id}/tasks/{id}` | write; title, body, due/`clear_due`, reminder/`clear_reminder`, importance, status (`completed` marks it done) |
| `delete_task` | `DELETE /me/todo/lists/{id}/tasks/{id}` | write |

Task titles, bodies and list names are wrapped as outsider text (a flagged
mail becomes a task titled with its subject). The status filter is from
Microsoft's documentation ("supports some of the OData query parameters") and
has not been run against the tenant.

## Meetings (opt-in, M365_MCP_MEETINGS=on)

Off unless `M365_MCP_MEETINGS=on`, which adds `OnlineMeetings.ReadWrite`,
`OnlineMeetingTranscript.Read.All`, `OnlineMeetingRecording.Read.All`,
`OnlineMeetingArtifact.Read.All` and `OnlineMeetingAiInsight.Read.All`
(`MEETINGS_SCOPES`) to the requested scopes, and
ten tools. `CallRecordings.Read.All` and `CallTranscripts.Read.All` are not
requested: they cover ad hoc calls, which no tool here reads. **Every one
reaches the signed-in user's own meetings, through `/me`, on every mount**: on
The delegate endpoint the delegate reads and creates the delegate's meetings, never the principal's.
No tool takes a user argument (the schemas refuse unknown fields); the one
route that needs a user id gets the caller's own id from `GET /me` on every
call. Graph answers `/me/onlineMeetings` for meetings the user organised or was
invited to.

| Tool | Graph call | Notes |
|---|---|---|
| `get_online_meeting` | `GET /me/onlineMeetings/{id}` | subject and names wrapped, UPNs validated, join link validated |
| `find_online_meeting` | `GET /me/onlineMeetings?$filter=JoinWebUrl eq '{url}'` | the link must be https on a Microsoft host; `found: false` when Graph has none |
| `list_meeting_transcripts` | `GET /me/onlineMeetings/{id}/transcripts` | paged, `top` 1 to 50 |
| `get_meeting_transcript` | `GET /me/onlineMeetings/{id}/transcripts/{tid}/content`, `Accept: text/vtt` | VTT to `[hh:mm:ss] Speaker: words`, wrapped; 32 Ki-character windows via `text_offset`; on a 403 asks once more for the unattributed format (tenant speaker attribution off); 8 MiB ceiling |
| `list_meeting_recordings` | `GET /me/onlineMeetings/{id}/recordings` | metadata and `durationSeconds` only; the video is never fetched and Graph gives no byte size; paged, `top` 1 to 50 |
| `list_attendance_reports` | `GET /me/onlineMeetings/{id}/attendanceReports` | paged |
| `get_attendance_report` | `GET …/attendanceReports/{rid}` and `…/attendanceRecords` | records paged; addresses validated, names wrapped |
| `list_meeting_ai_insights` | `GET /me?$select=id`, then `GET /copilot/users/{own id}/onlineMeetings/{id}/aiInsights` | v1.0; needs a Copilot licence; paged |
| `get_meeting_ai_insight` | `GET /me?$select=id`, then `…/aiInsights/{iid}` | notes, action items and mentions, all wrapped |
| `create_online_meeting` | `POST /me/onlineMeetings` | the one write (`readOnlyHint: false`): body is exactly `subject`, `startDateTime`, `endDateTime`; no participants, so **nobody is invited or emailed**, and the meeting is on no calendar. Sent once; a 5xx is an unknown outcome |

Not built, from Microsoft's v1.0 reference: `getAllTranscripts` and
`getAllRecordings` (meetings and ad hoc calls) are application-only; ad hoc
call transcripts and recordings have a delegated get-by-id but no delegated
way to learn a call id; `callRecords` is application-only. A continuation
Graph names under `/users/{id}` instead of `/me` is not followed; the page says
`complete: false`.

## Teams writes (opt-in, M365_MCP_TEAMS_WRITE=on)

Off unless `M365_MCP_TEAMS_WRITE=on`, which adds `Chat.Create`,
`ChatMessage.Send`, `ChatMember.ReadWrite`, `ChannelMessage.Send`,
`ChannelMessage.ReadWrite`, `ChannelMessage.Read.All` (the guard read before
an edit or a delete), `ChannelSettings.ReadWrite.All`, `ChannelMember.Read.All`,
`TeamMember.Read.All` and `Chat.ReadWrite` (chat triage) to the requested scopes. **Every tool acts as
whoever is signed in, never as or for anybody else**, on the owner mount and
the delegate mount alike: The delegate posts as the delegate, because Graph
has no delegated route to post as another user.

| Tool | Graph call | Notes |
|---|---|---|
| `send_chat_message` | `POST /chats/{id}/messages` | also on every delegate mount; there only a configured actor may call it unless this family is on |
| `create_chat` | `GET /me`, `POST /chats` | `oneOnOne` (one other) or `group` (two to fifty others, optional `topic`); the signed-in user is always a member; members are bare UPNs or addresses bound as `users('…')`, all as `owner`; an existing one-on-one chat comes back instead of a new one |
| `add_chat_member` | `GET /me/chats/{id}`, `POST /chats/{id}/members` | group chats only; **`member_sees_chat: true` required**; history shared only with `share_history: all` or an RFC 3339 instant |
| `remove_chat_member` | `GET /me`, `GET /me/chats/{id}`, `GET /me/chats/{id}/members`, `DELETE /chats/{id}/members/{membership}` | group chats only; **`member_loses_access: true` required**; `member` is an `email` or `userId` from `list_chat_members`; never yourself |
| `list_chat_members` | `GET /me/chats/{id}/members` | paged; display names wrapped |
| `send_channel_message` | `GET /me/joinedTeams`, `POST /teams/{t}/channels/{c}/messages` | joined teams only |
| `reply_to_channel_message` | `GET /me/joinedTeams`, `POST …/messages/{m}/replies` | joined teams only |
| `edit_channel_message` | `GET /me/joinedTeams`, `GET /me`, `GET …/messages/{m}[/replies/{r}]`, `PATCH` the same | your own messages only: the author's user id must be `/me`'s |
| `delete_channel_message` | as edit, then `POST …/softDelete` | your own messages only; an already deleted one is refused |
| `get_channel` | `GET /me/joinedTeams`, `GET /teams/{t}/channels/{c}?$select=…` | joined teams only; `email` and `summary` not requested |
| `update_channel` | `GET /me/joinedTeams`, `PATCH /teams/{t}/channels/{c}` | `display_name` and/or `description`; joined teams only |
| `list_team_members` | `GET /me/joinedTeams`, `GET /teams/{t}/members?$top=` | paged, `top` 1 to 999 (default 100) |
| `list_channel_members` | `GET /me/joinedTeams`, `GET /teams/{t}/channels/{c}/members?$top=` | paged, `top` 1 to 999 (default 100) |

- **Joined teams only.** Microsoft documents the channel endpoints as
  supporting admin permissions: a Teams service admin can reach teams they
  are not a member of. So every channel write, `get_channel` and both team
  member lists first read the caller's own `/me/joinedTeams` and refuse a team
  that is not in it, before anything else is read or written. A guard that
  cannot finish its traversal refuses too. A team reached only through a
  shared channel is not a joined team and is refused.
- **Who hears about it.** Posting, replying, creating a chat with named people
  and renaming a channel notify exactly the people the call is about, so they
  take no flag. Adding somebody to a chat (they see it, and its history if
  asked) and removing somebody (they lose it) are side effects on a third
  person and each needs its flag. @mentions notify the people they name and
  take no flag either.
- Every write is sent once; a 5xx is an unknown outcome that says where to
  look, never retried. Every tool is `readOnlyHint: false` except the four
  reads. No tool takes a user to act as or for, and the schema refuses one.
- **Not observed against Graph.** Request shapes are from Microsoft's v1.0
  pages and pinned by transport tests against a stub.

## Directory (opt-in, M365_MCP_DIRECTORY=on)

Off unless `M365_MCP_DIRECTORY=on`, which adds `DIRECTORY_SCOPES`
(`config.rs`) to the requested scopes and fourteen read-only tools. Nothing
here writes; `get_mail_tips` is a `POST` to an action that reads.

| Tool | Graph call | Notes |
|---|---|---|
| `find_people` | `GET /me/people` (`$search` optional) | the signed-in user's **own** relevant people; on a delegate mount the actor's own, never the principal's; paged |
| `search_users` | `GET /users?$search="displayName:…" OR "mail:…" OR "userPrincipalName:…"` | `ConsistencyLevel: eventual`, `$count=true`; profile summary; paged |
| `get_user` | `GET /users/{id or UPN}?$select=…` and `GET /users/{id or UPN}/manager?$select=…` | directory profile fields only; no manager is `manager: null` with `managerStatus` |
| `get_profile_photo` | `GET /me/photos/{size}/$value` or `GET /users/{id or UPN}/photos/{size}/$value` | 96x96 default; embedded image resource, never text; at most 256 KiB; no photo is `found: false` |
| `search_groups` | `GET /groups?$search=…` | `ConsistencyLevel: eventual`; description wrapped; paged |
| `get_group` | `GET /groups/{id}?$select=…` | description wrapped |
| `list_group_members` | `GET /groups/{id}/members?$select=…&$count=true` | direct members only, each with its kind; hidden membership is a refusal; paged |
| `list_my_groups` | `GET /me/memberOf/microsoft.graph.group` | the signed-in user's own direct groups; paged |
| `search_org_contacts` | `GET /contacts?$search=…` | organisation contacts, not Outlook contacts; Microsoft requires a directory role; paged |
| `get_org_contact` | `GET /contacts/{id}?$select=…` | |
| `get_organization` | `GET /organization?$select=…` | whitelisted fields |
| `get_people_settings` | `GET /admin/people` | profile card properties, pronouns; needs Tenant or People Administrator, else a refusal naming it |
| `list_group_settings` | `GET /groupSettings?$select=…` | needs Directory Readers or above, else a refusal naming it; paged |
| `get_mail_tips` | `POST /me/getMailTips`, or `POST /users/{principal}/getMailTips` for a delegate actor | up to 20 addresses; automatic replies (stripped, wrapped), full mailbox, restrictions, member counts; routed like the mail reads |

- **Nothing reads another user's mailbox, calendar, chats or files**, and every
  lookup's description says so. `/users/{id}` is built in one function
  (`directory::user_base`) from an id or UPN refused if it carries `/`, `\`,
  `?`, `%`, whitespace or `..`, and the only things appended to it are the
  profile `$select`, `/manager` and `/photos/{size}/$value`. No tool reaches
  `/users/{someone}/people`, and a continuation Graph offers on one is refused.
- A 403 is a refusal that names the permission (and, for the settings and the
  organisation contacts, the role), never an empty answer.
- `getMailTips`: Microsoft names `Mail.Read` (already requested) as least
  privileged and `Mail.Read.Shared` / `MailTips.ReadBasic.Shared` as higher.
  `MailTips.ReadBasic.Shared` is in `DIRECTORY_SCOPES` for the delegate route.
- Graph's documentation, not a live tenant, is the source of every request
  shape here.

## Scheduling (opt-in, `M365_MCP_SCHEDULING=on`)

Scopes added: owner mount `Calendars.Read.Shared` (findMeetingTimes' least
privileged) and `Calendars.ReadWrite` (the event actions); a delegate mount
adds nothing, because it already asks for `Calendars.ReadWrite.Shared`.

Reads are routed like the calendar reads: a configured delegate actor reads
as the principal's calendar (`mailboxOwner`/`readAs`), everybody else their
own. Writes go through `writing_for`: on a delegate mount only a configured
actor, in the principal's calendar; on an owner mount the user's own.

| Tool | What it does | Graph |
|---|---|---|
| `get_schedule` | Free/busy for 1–20 addresses over a local window; `availabilityView` digits, busy items (subject/location wrapped), working hours; times in UTC | `POST {base}/calendar/getSchedule` (read-only POST) |
| `find_meeting_times` | Suggested slots for the organiser and attendees, with confidence and availability; nothing booked | `POST {base}/findMeetingTimes` (read-only POST) |
| `list_event_instances` | Occurrences and exceptions of a series in a window (days or ISO 8601); pages with `nl_` handles | `GET {base}/events/{id}/instances` |
| `list_event_attachments` | Attachment metadata (never the bytes), `kind` file/item/reference | `GET {base}/events/{id}/attachments?$select=…` |
| `get_reminders` | Reminders firing in a window, UTC | `GET {base}/reminderView(startDateTime='…',endDateTime='…')` |
| `list_event_changes` | calendarView delta: baseline, then `delta_link` (7 days, in memory) for changes; `present`/`deleted` | `GET {base}/calendarView/delta`, `Prefer: odata.maxpagesize` |
| `snooze_reminder` | Postpone a reminder to a local time | `POST {base}/events/{id}/snoozeReminder` |
| `dismiss_reminder` | Dismiss a reminder | `POST {base}/events/{id}/dismissReminder` |
| `cancel_event` | Cancel a meeting the owner organises; emails every attendee; needs `notify_attendees: true`, `apply_to_series` for a series master | `GET` guard, then `POST {base}/events/{id}/cancel` |
| `forward_event` | Send the invitation to 1–20 new addresses | `GET` guard, then `POST {base}/events/{id}/forward` |

## Rooms (opt-in, `M365_MCP_ROOMS=on`)

Scope added: `Place.Read.All`, which **requires admin consent**. Directory
lookups, the same on every mount; a 403 names the permission.

| Tool | What it does | Graph |
|---|---|---|
| `list_room_lists` | The tenant's room lists, paged | `GET /places/microsoft.graph.roomlist` |
| `list_rooms` | Every room, or one room list's (`room_list` = its email), paged; capacity, building, floor, accessibility, equipment | `GET /places/microsoft.graph.room`, `GET /places/{email}/microsoft.graph.roomlist/rooms` |

## Mail triage (opt-in, `M365_MCP_MAIL_TRIAGE=on`)

Changes one message at a time and reads what changed in a folder. Message
writes follow the delegate routing: on an owner mount they change the
signed-in user's own `/me` mailbox; on a delegate mount only a configured
actor may call them, and they change the principal's mailbox. Nothing is sent
and nothing is permanently deleted. The furthest a message goes is Deleted
Items.

| Tool | What it does | Routing |
|---|---|---|
| `move_message` | Moves a message to `inbox`, `archive`, `deleteditems`, `junkemail` or a folder id. | delegate write (`writing_for`) |
| `set_message_read` | Marks a message read or unread. | delegate write |
| `flag_message` | Sets the flag to `flagged` (with optional start and due times), `complete` or `notFlagged`. | delegate write |
| `set_message_categories` | Replaces a message's categories (up to 25). | delegate write |
| `list_message_changes` | Reads what changed in a folder. The first call takes a baseline, paged with `next_link`. The last page returns a `delta_link` handle, kept for seven days in memory, for the next sync. | routed read (`reading_for`) |
| `list_focused_inbox_overrides` | Lists the signed-in user's own Focused Inbox overrides. | own-account read |
| `set_focused_inbox_override` | Routes a sender to Focused or Other. If an override for that sender already exists, Graph updates it. | own-account write |
| `delete_focused_inbox_override` | Removes an override. | own-account write |

Scopes: `Mail.ReadWrite` on an owner mount. A delegate mount already asks for
`Mail.ReadWrite.Shared`, which covers the message writes for the principal.

## Inbox rules and categories (with `M365_MCP_MAILBOX_SETTINGS=on`)

These are always the signed-in user's own, on every mount, like the mailbox
settings beside them. They need `MailboxSettings.ReadWrite`, which has no
`.Shared` form.

| Tool | What it does |
|---|---|
| `list_inbox_rules` | Lists rules with their conditions, exceptions and actions. `sendsMailOut` flags a rule (made in Outlook) that forwards or redirects. |
| `create_inbox_rule` | Creates a rule. Conditions: sender addresses, text in sender, subject, body or recipients, attachments, importance, sent to, only to or cc me. Actions: move to folder, mark read, assign categories, mark importance, stop processing. **Forwarding, redirecting and permanent deletion are refused.** With no `sequence`, the rule runs after every existing rule. |
| `update_inbox_rule` | Changes only the fields given. A conditions, actions or exceptions object replaces the rule's whole object. |
| `delete_inbox_rule` | Deletes a rule. |
| `list_master_categories` | Lists the category list with colour names. |
| `create_master_category` | Adds a category with a colour given as a name, `presetN` or `none`. |
| `delete_master_category` | Removes a category. |

## Chat triage (with `M365_MCP_TEAMS_WRITE=on`)

Registered under the Teams-writes switch (`src/teams_triage.rs`). Everything
acts as and for the signed-in user, on every mount; no argument names a user.

| Tool | What it does | Endpoint |
|---|---|---|
| `mark_chat_read` | Mark one of your chats read, for you only | `POST /chats/{id}/markChatReadForUser` |
| `mark_chat_unread` | Mark it unread (last message, or everything after `unread_after`) | `POST /chats/{id}/markChatUnreadForUser` |
| `hide_chat` / `unhide_chat` | Hide or show a chat in your own list | `POST /chats/{id}/hideForUser` / `unhideForUser` |
| `pin_chat_message` / `unpin_chat_message` | Pin or unpin for every chat member | `POST` / `DELETE /chats/{id}/pinnedMessages[/{id}]` |
| `set_reaction` / `remove_reaction` | React with one emoji to a chat message, or to a channel message or reply in a team you joined | `POST …/messages/{id}[/replies/{id}]/setReaction` / `unsetReaction` |
| `list_pinned_messages` | Pins of one of your chats, each with its message (pages) | `GET /chats/{id}/pinnedMessages?$expand=message` |
| `list_associated_teams` | Teams you reach, including those reached only through a shared channel | `GET /me/teamwork/associatedTeams` |

The `user` in the read-state and hide bodies is always the id `GET /me`
answers on that call plus the tenant of the validated token. Channel
reactions first pass the joined-team guard.

## Presence (opt-in, `M365_MCP_PRESENCE=on`)

| Tool | What it does | Endpoint |
|---|---|---|
| `get_my_presence` | Your own availability, activity, status message, out-of-office | `GET /me/presence` |
| `get_presence` | Up to 50 people's presence, by object id (or UPN when the directory tools are on) | `POST /communications/getPresencesByUserId` |
| `set_my_presence` | Available, Busy, DoNotDisturb, BeRightBack, Away or Offline, optional expiry (1–10080 min) | `POST /users/{own id}/presence/setUserPreferredPresence` |
| `clear_my_presence` | Back to activity-based presence | `POST /users/{own id}/presence/clearUserPreferredPresence` |
| `set_status_message` | Plain text, ≤280 chars, optional expiry, in minutes or as local time + zone | `POST /users/{own id}/presence/setStatusMessage` |
| `clear_status_message` | Sets an empty message (not documented as a clear) | same |

Scopes: `Presence.Read.All`, `Presence.ReadWrite`. The
writes take the caller's id from `GET /me`; they are visible org-wide and a
preferred presence shows only while the user has a Teams session.

## Search (opt-in, `M365_MCP_SEARCH=on`)

| Tool | What it does | Endpoint |
|---|---|---|
| `search_teams_messages` | Microsoft Search over your Teams messages (pages) | `POST /search/query` `chatMessage` |
| `search_calendar` | Your own primary calendar (pages) | `POST /search/query` `event` |
| `search_files` | OneDrive/SharePoint: `files`, `listItems` or `sites` (pages) | `POST /search/query` `driveItem`/`listItem`/`site` |
| `copilot_retrieve` | Relevant text extracts from SharePoint or OneDrive; needs a Copilot licence | `POST /copilot/retrieval` |

Scopes: `ChannelMessage.Read.All`, `Files.Read.All`, `Sites.Read.All`.
All four are reads sent with `post_for_read`. Microsoft Search
does not search a delegated mailbox, so on the delegate mount everyone
searches their own. Paging: the `next_link` handle stands for
`search:from={offset}` and is bound to tool, query, kind and `top`.

## Planner (opt-in, `M365_MCP_PLANNER=on`)

Planner with the signed-in user's own access, on every mount: The delegate signed in
reads and writes the delegate's Planner, never the principal's. Scopes: `Tasks.ReadWrite`,
`Group.Read.All`.

| Tool | What it does |
|---|---|
| `list_my_planner_tasks` | Tasks assigned to the signed-in user across all plans (`/me/planner/tasks`), paged; `status: open` leaves out completed ones, page by page |
| `list_my_plans` | Plans shared with the signed-in user (`/me/planner/plans`), paged |
| `list_plan_tasks` | Every task in one plan, paged |
| `list_plan_buckets` | The buckets of one plan, paged |
| `get_planner_task` | One task plus its details: description, checklist, references (all wrapped) |
| `create_planner_task` | New task; `assign_to_me` assigns the caller (id from `GET /me`); `assignee_ids` assigns others and needs `notify_assignees: true`, because Planner tells them; `description` is written right after the task is there, and `descriptionSaved` says whether that worked |
| `update_planner_task` | Title, due / `clear_due`, `percent_complete` (100 completes), bucket, priority; reads the task first and sends its etag in `If-Match`, so a concurrent change is refused (412), never overwritten |

`due` is RFC 3339 with an offset (sent in UTC) or a date (sent as 12:00 UTC on
that date); a local time without an offset is refused.

## OneNote (opt-in, `M365_MCP_ONENOTE=on`)

The signed-in user's own `/me/onenote` by default, on every mount. Every
OneNote tool also takes `group_id` (a team's or Microsoft 365 group's
notebooks) or `site_id` (a SharePoint site's notebooks); handles are bound to
whose notebooks they list. Scopes: `Notes.ReadWrite` and, for group and site
notebooks, `Notes.ReadWrite.All`.

| Tool | What it does |
|---|---|
| `list_notebooks` | Own notebooks, incl. shared-with-me, paged |
| `list_notebook_sections` | Sections of one notebook, paged |
| `list_section_pages` | Pages of one section, `top` 1–100 (default 20), paged |
| `get_page_content` | One page as plain text reduced from its HTML, wrapped, in 32 Ki-character windows (`text_offset` / `textNextOffset`) |
| `create_page` | New page from a plain-text title and body, and a `table` of plain-text cells; every line a paragraph, all markup escaped, sent as `text/html` |
| `append_to_page` | Appends escaped plain-text paragraphs and a `table` to the page body (one `append` command on `body`) |

## To Do checklists and links (part of `M365_MCP_TASKS=on`)

Always the caller's own `/me/todo`. No new scope.

| Tool | What it does |
|---|---|
| `list_checklist_items` | Sub-steps of one task, paged |
| `add_checklist_item` / `update_checklist_item` / `delete_checklist_item` | Add, rename or tick, delete a step |
| `list_linked_resources` | Links back to a task's source (URL returned as wrapped text, never as a followable link) |
| `add_linked_resource` / `delete_linked_resource` | Add (https only) or remove such a link |

## File writes (opt-in, `M365_MCP_FILES_WRITE=on`)

Adds delegated `Files.ReadWrite.All`, which must be consented on the
registration first. Every tool acts with the signed-in user's own access on
every mount: `/me/drive` when `drive_id` is omitted, `/drives/{id}` for a
library. A delegate signed in on the shared endpoint writes with her own
access, never the principal's.

| Tool | Writes | What it does |
|---|---|---|
| `upload_file` | yes | Uploads one new file, up to 4 MiB, into a folder (or the root) as `content_base64` or `content_text`. `conflict_behavior` is `fail` (the default), `rename` or `replace`. |
| `create_folder` | yes | Creates a folder. `conflict_behavior` is `fail` or `rename`. |
| `move_item` | yes | Moves an item to another folder in the same drive, optionally renaming it. |
| `rename_item` | yes | Renames an item in place. |
| `copy_item` | yes | Starts an asynchronous copy and reports `started`. Graph's monitor URL is never followed. |
| `delete_item` | yes | Deletes an item to the recycle bin. |
| `create_sharing_link` | yes | Creates a `view` or `edit` link with scope `organization` or `users`. An anonymous link is refused, and so is an omitted scope. |
| `invite_to_item` | yes | Grants access and **emails an invitation**. Needs `send_invitation: true`, bare addresses (20 at most) and a role of `read` or `write`. Sign-in is always required. |
| `add_table_rows` | yes | Appends rows to an Excel table, 500 rows × 100 cells at most. Text starting with `=` is refused. |
| `list_item_permissions` | no | Lists who has access: links, grantees and invitations. |
| `list_worksheets` | no | Lists a workbook's worksheets. |
| `list_workbook_tables` | no | Lists a workbook's tables. |
| `get_workbook_range` | no | Reads up to 5,000 cells. Cell text comes back wrapped; numbers come back in place. |
| `convert_file` | no | Converts a file of 2 MB or less to PDF, or a Loop or whiteboard file to HTML. The result comes as embedded resource parts of 512 KiB at most; it is never sent as text. |

The Excel tools need `Files.ReadWrite` even to read, because Microsoft names
no read-only permission for the workbook API.

## SharePoint list writes (opt-in, `M365_MCP_SHAREPOINT_WRITE=on`)

Adds delegated `Sites.ReadWrite.All`. Every tool acts with the signed-in
user's own access on every mount.

| Tool | What it does |
|---|---|
| `create_list_item` | Adds an item. `fields` maps column internal names to text, a number, true/false or null, 50 at most. |
| `update_list_item` | Changes the given fields; every other field keeps its value. |
| `delete_list_item` | Deletes an item to the site recycle bin. |

Lookup, person and multi-choice values (objects or lists) are refused rather
than guessed.

## Own mail and calendar (opt-in, `M365_MCP_SELF_WRITES=on`)

Off unless `M365_MCP_SELF_WRITES=on`, which adds delegated `Mail.ReadWrite`,
`Mail.Send`, `Calendars.ReadWrite` and `Files.Read.All` (large attachments are
read from OneDrive or SharePoint) to every sign-in.

The switch does two things.

**It opens the draft and event tools to the account's owner.**
`create_draft`, `create_reply_draft`, `create_reply_all_draft`,
`update_draft`, `delete_draft`, `create_event`, `update_event`,
`delete_event` and `respond_to_event` are listed on the owner mount and write
the signed-in user's own `/me`. On the delegate endpoint the principal signed
in writes his own mailbox and calendar with them instead of being refused.
Every other `writing_for` write (contacts, mail triage, scheduling) opens to
him the same way. A configured delegate is unchanged (the principal's mailbox
under `/users/{principal}`), anybody else is still refused, and the
`*_on_behalf` sends stay delegate-only because they set `from` and `sender`.

`create_event` takes `recurrence` (daily, weekly or monthly, `interval`, weekly
`days_of_week`, and `until` or `count`) and `online_meeting: true` for a Teams
meeting. `optional_attendees` invites people who need not come.

**It adds these tools:**

| Tool | Whose | What it does |
|---|---|---|
| `send_mail` | caller's own, every mount | `POST /me/sendMail`, saved to Sent Items; text unless `body_type: html`; importance |
| `send_draft` | caller's own | reads the draft, refuses a non-draft or one with no recipient, then `POST /me/messages/{id}/send` |
| `reply_to_message`, `reply_all_to_message` | caller's own | `POST /me/messages/{id}/reply` / `replyAll` with a text `comment` |
| `forward_message` | caller's own | `POST /me/messages/{id}/forward`, bare addresses only |
| `add_draft_attachment` | where the draft tools write | under 3 MB from `content_base64`, or a OneDrive/SharePoint file up to 150 MB fetched and uploaded by the server through an upload session; a delegate only into a draft the draft tools wrote |
| `add_event_attachment` | where the event tools write | the same sources; the event must be organised there, and attendees need `notify_attendees: true` |
| `create_mail_folder`, `rename_mail_folder`, `move_mail_folder`, `delete_mail_folder` | caller's own | well-known folder names are refused for rename, move and delete; for an id, Exchange decides. A folder with contents needs `delete_contents: true` |
| `copy_message` | caller's own | `POST /me/messages/{id}/copy` |
| `create_calendar`, `delete_calendar` | caller's own | the default calendar is refused; deleting needs `delete_events: true` |
| `list_calendar_shares`, `share_calendar`, `update_calendar_share`, `revoke_calendar_share` | caller's own primary calendar | every grant needs `grant_standing_access: true`; `delegateWithPrivateEventAccess` also `include_private_events: true` |
| `get_work_plan`, `set_work_plan` | caller's own | v1.0 work hours and locations: occurrences for up to 62 days; a weekly office/remote recurrence |

Every write is sent once and never retried; an unknown outcome says where to
look. Sending, replying and forwarding reach whoever is named, including
people outside the organisation, and are marked open world.

## Contact folders, photos and changes (with `M365_MCP_CONTACTS=on`)

Routed exactly like the rest of the contacts family: on a delegate mount a
configured delegate reads and writes the principal's contacts (the principal
signed in there and anybody else are refused for the writes), on an owner
mount the signed-in user's own. Nobody is notified.

| Tool | What it does | Graph |
|---|---|---|
| `create_contact_folder` | New folder, under the default Contacts folder or inside `parent_folder_id` | `POST {base}/contactFolders`, `…/{id}/childFolders` |
| `delete_contact_folder` | Deletes a folder **and every contact in it**; needs `contacts_deleted_too: true` | `DELETE {base}/contactFolders/{id}` |
| `get_contact_photo` | The contact's photo as an embedded image (≤ 256 KiB); `found: false` when none | `GET {base}/contacts/{id}/photo/$value` |
| `set_contact_photo` | Replaces the photo with a base64 JPEG or PNG (≤ 4 MB, type checked by its bytes) | `PUT {base}/contacts/{id}/photo/$value` |
| `list_contact_changes` | Contact delta on one folder: baseline pages, then a `delta_link` handle (7 days, lost on restart) that reads what was added, changed or deleted | `GET {base}/contactFolders/{id}/contacts/delta` |

Graph documents the contact delta per folder only, so `folder_id` is
required; the default Contacts folder's id is the `parentFolderId` on any
contact in it.

## Profile (opt-in, `M365_MCP_PROFILE=on`)

Always the signed-in user's own `/me`, on every mount, whoever is signed in.
Reads need only `User.Read`; the two writes need `User.ReadWrite`, which this
switch requests and which must be **consented before the switch is turned on**.
Both writes are visible to the whole
organisation.

| Tool | What it does | Graph |
|---|---|---|
| `get_my_settings` | Content-discovery and item-insights privacy settings | `GET /me/settings`, `/me/settings/itemInsights` |
| `list_my_licenses` | Assigned SKUs and service plans | `GET /me/licenseDetails` |
| `list_my_direct_reports` | Up to 100 direct reports, names wrapped, `complete` false beyond that | `GET /me/directReports` |
| `list_my_devices` | Registered and owned devices | `GET /me/registeredDevices`, `/me/ownedDevices` |
| `list_supported_time_zones` | Outlook's time zone aliases, Windows or IANA | `GET /me/outlook/supportedTimeZones(…)` |
| `list_supported_languages` | Outlook's locales | `GET /me/outlook/supportedLanguages` |
| `translate_exchange_ids` | Converts up to 100 item ids between entryId, ewsId, immutableEntryId, restId, restImmutableEntryId; routed like the mail reads | `POST {base}/translateExchangeIds` |
| `update_my_profile` | One of aboutMe, mySite (https), birthday, interests, pastProjects, responsibilities, schools, skills per call | `PATCH /me` |
| `set_my_photo` | Replaces the own profile photo with a base64 JPEG or PNG (≤ 4 MB) | `PUT /me/photo/$value` |

## Chat edits, inline images and mentions (with `M365_MCP_TEAMS_WRITE=on`)

Under the Teams writes switch, always as the signed-in user, in their own chats
and joined teams, on every mount (the delegate edits the delegate's messages, never the principal's).

| Tool | What it does | Graph |
|---|---|---|
| `edit_chat_message` | Replace the text of your own chat message (read first; somebody else's or a deleted one is refused) | `PATCH /chats/{id}/messages/{id}` |
| `delete_chat_message` | Soft-delete your own chat message | `POST /users/{own id}/chats/{id}/messages/{id}/softDelete` |
| `undelete_chat_message` | Restore your own deleted chat message | `POST /users/{own id}/chats/{id}/messages/{id}/undoSoftDelete` |
| `undelete_channel_message` | Restore your own deleted channel message or reply, in a team you joined | `POST /teams/{t}/channels/{c}/messages/{m}[/replies/{r}]/undoSoftDelete` |
| `rename_chat` | Rename a group chat you are in (≤ 250 characters, no `:`) | `PATCH /chats/{id}` |
| `get_message_hosted_content` | Read an image pasted into a chat or channel message (an id from its `hostedContentIds`), as embedded-resource parts of ≤ 512 KiB (≤ 8 MiB in all) | `GET …/messages/{m}/hostedContents/{h}/$value` |

`send_chat_message`, `send_channel_message` and `reply_to_channel_message` take
an optional `mentions` list (`user_id` GUID, `display_name`): place each in the
plain-text `content` as `{@0}`, `{@1}` … exactly once. The text is HTML-escaped
here and only the `<at>` elements built here are markup; a mention notifies the
person named.

`list_chat_messages` (and every chat/channel message projection) now carries a
`callEvent` on a call's system message: `callId`, `callTranscriptICalUid`,
`callRecordingUrl` (https on a Microsoft host only), status, durations,
initiator, organiser and participants. Whether `callId` is the id
`/me/adhocCalls/{id}` takes is **not documented**; one live call would settle it.

## Recent transcripts and meeting options (with `M365_MCP_MEETINGS=on`)

| Tool | What it does | Graph |
|---|---|---|
| `list_recent_meeting_transcripts` | Walk your own calendar over a window (default 14 days, at most 62), follow each Teams join link to its meeting and list its transcripts (an occurrence of a series lists only its own); per event `status` is `found`, `noTranscript`, `noOnlineMeeting`, `cancelled`, `notFound`, `expired`, `tenantDisabled`, `forbidden` or `error`. Pages with `next_link` | `GET /me/calendarView`, `GET /me/onlineMeetings?$filter=JoinWebUrl eq …`, `GET /me/onlineMeetings/{id}/transcripts` |
| `update_online_meeting` | Change `recordAutomatically`, `allowRecording`, `allowTranscription`, lobby bypass and presenters of a meeting you organised | `PATCH /me/onlineMeetings/{id}` |

A delegated token cannot list all transcripts (`getAllTranscripts` is
application-only), so the walk is the delegated route. It works for meetings you
were invited to as well as ones you organised; a meeting created with
`create_online_meeting` is on no calendar and is not seen.

## SharePoint lists, pages and file details (with `M365_MCP_SHAREPOINT=read`)

Twelve more read-only tools join the SharePoint read tools, with the
signed-in user's own access on every mount (`Sites.Read.All`; no new scope). Before them no tool read a SharePoint list or
a site page: `sharepoint_list_items` lists folder children.

| Tool | What it reads |
|---|---|
| `sharepoint_list_lists` | A site's lists and libraries: id, template, hidden. Pages. |
| `sharepoint_get_list` | One list with every column: internal `name` (what filters and the list writes use), display name, type, required, read-only, hidden, indexed, choices. |
| `sharepoint_list_list_items` | A list's items with their values; `filter` (up to five conditions, `eq ne gt ge lt le startswith` on internal names), `order_by`/`descending`, `fields`. Pages with a handle bound to the whole query. A filter or sort on an unindexed column sends Microsoft's `Prefer: HonorNonIndexedQueriesWarningMayFailRandomly` and works only under 5,000 items. |
| `sharepoint_get_list_item` | One item with every value, content type, created/modified by. |
| `sharepoint_list_item_versions` | An item's versions with the values of each. Pages. |
| `sharepoint_list_items_delta` | A list baseline, then changes since, via a seven-day `delta_link` handle; `change: deleted` marks removals. Pages. |
| `sharepoint_list_pages` | A site's pages and news posts (`news_only` filters here, per page). Pages. |
| `sharepoint_get_page` | One page's canvas section by section: text web parts as stripped, wrapped text (64 KiB budget, `textTruncated`), other web parts named by type with their title. |
| `sharepoint_get_file_preview` | A short-lived embeddable viewer link (acts as the user; never forward it). Kept only on a Microsoft host. |
| `sharepoint_get_thumbnails` | Thumbnail sizes and one thumbnail (≤ 256 KiB) as an embedded resource, fetched without the bearer from SharePoint. |
| `sharepoint_get_item_analytics` | View and viewer counts, all time or last seven days. |
| `sharepoint_get_sensitivity_labels` | The labels assigned to a file, by id. |

List values, names, descriptions, choices and page text are written by
colleagues and come back wrapped; a text value is cut at 8,000 characters and
named in `truncatedFields`.

## Site pages (with `M365_MCP_SHAREPOINT_WRITE=on`)

| Tool | What it does |
|---|---|
| `create_site_page` | Drafts a page from plain-text blocks (paragraph, heading 2–4, bullets, numbered) in sections (`oneColumn`, `twoColumns`, `threeColumns`, `oneThirdLeftColumn`, `oneThirdRightColumn`, `fullWidth`). Every character is escaped; nothing a caller passes becomes markup. A draft is visible to nobody else. |
| `update_site_page` | Title, description, or the **whole** canvas (Graph cannot patch part of it). |
| `publish_site_page` | Makes the page visible to the site's readers (open world). |
| `promote_page_to_news` | Turns it into a news post; one-way, so `permanent: true` is required. |
| `delete_site_page` | To the site recycle bin. |

Standard web parts (Image, Quick Links, …) are not authored: Graph documents
their `data` shape only for Image, and that needs the image's SharePoint list
and item ids. Graph cannot schedule a publish, copy a page, check one in or out,
or demote news.

## File lifecycle (with `M365_MCP_FILES_WRITE=on`)

| Tool | What it does |
|---|---|
| `restore_file_version` | Makes an earlier version current (adds a version; reversible). |
| `checkout_file`, `checkin_file`, `discard_checkout` | Lock, release with a comment (`check_in_as` published/unspecified), or throw away a checkout. |
| `update_item_permission`, `remove_item_permission` | Change a sharing permission's role, or revoke it. Nobody is emailed. |
| `follow_item`, `unfollow_item`, `list_followed_items` | The user's followed files. |
| `start_upload_session`, `upload_file_chunk`, `upload_session_status`, `cancel_upload_session` | Upload up to 250 MiB in chunks of 3.75 MiB (a multiple of 320 KiB except the last). Graph's upload link is a credential and **stays on the server** behind a seven-day handle; chunks go to it without the Graph bearer, pinned to `*.sharepoint.com`, no redirects. |

## Excel additions (with `M365_MCP_FILES_WRITE=on`)

Besides `list_worksheets`, `list_workbook_tables`, `get_workbook_range` and
`add_table_rows`:

| Tool | Class | What it does |
|---|---|---|
| `open_workbook_session` | own write | Opens a workbook session and returns a `session` handle. With `persist_changes: false` nothing done in it is ever saved, so cells can be changed, recalculated and read back without the file changing (`persisted: false` on every result). |
| `close_workbook_session` | own write | Closes it; a non-persisting session's changes are discarded. |
| `update_workbook_range` | own write | Writes `values`, `formulas` and `number_format` grids exactly the size of `address` (≤ 5,000 cells). A formula needs `allow_formulas: true`, and so does a value starting with `=`, `+`, `-` or `@` that is not a number; an apostrophe before it stores it as text. Formulas that reach outside the workbook (`WEBSERVICE`, `IMAGE`, `IMPORTTEXT`, `IMPORTCSV`, `HYPERLINK`, `RTD`, `CALL`, `REGISTER.ID`, `FILTERXML`, an external `[workbook]`, a `\\` path, DDE `|`) are refused even then. |
| `add_worksheet`, `create_workbook_table` | own write | A new sheet; a range turned into a table. |
| `sort_workbook_table`, `filter_workbook_table`, `clear_workbook_table_filters` | own write | Sort by up to 8 columns; filter one column by values or by up to two comparisons. |
| `calculate_workbook` | own write | Recalculates (`Recalculate`, `Full`, `FullRebuild`). |
| `list_workbook_charts`, `get_workbook_chart_image` | own read | The chart image is an embedded PNG resource (≤ 512 KiB), never text. |
| `list_workbook_names` | own read | Named ranges and constants, with what each refers to. |
| `call_workbook_function` | own read | One of 60 computing Excel functions (pmt, xirr, networkDays, vlookup, sumIfs, …), with scalar arguments or `{"address": "Sheet!A1:B2"}` ranges of the host workbook. |

`get_workbook_range`, `add_table_rows` and every tool above take an optional
`session`. The handle is bound to the signed-in user, the drive and the
workbook; Excel's own session id stays on the server.

## Planner additions (with `M365_MCP_PLANNER=on`)

New tools, all own-account and each etag-guarded (the object is read first,
its `@odata.etag` sent in `If-Match`, a 412 refused rather than retried):

| Tool | What it does |
|---|---|
| `update_planner_task_details` | Replace the description; add checklist items, tick, untick or remove them by id; add or remove https reference links. |
| `delete_planner_task` | Deletes the task for everyone in the plan. |
| `create_planner_bucket`, `update_planner_bucket`, `delete_planner_bucket` | A bucket that still holds tasks is deleted only with `delete_tasks: true`; its tasks are counted first. |
| `create_plan` | A plan in a Microsoft 365 group the caller belongs to. |
| `get_plan_categories`, `update_plan_categories` | Label names for `category1`…`category25`. |

## To Do attachments and changes (part of `M365_MCP_TASKS=on`)

| Tool | What it does |
|---|---|
| `list_task_attachments` | Names, types, sizes; not the bytes. Pages. |
| `add_task_attachment` | A file up to 3 MiB, as base64. |
| `delete_task_attachment` | Removes one. |
| `list_task_changes` | Delta per list: a baseline pages by `next_link`, its last page returns a `delta_link` handle (seven days, forgotten on restart) that later reads what was added, changed or removed. |

## OneNote additions (with `M365_MCP_ONENOTE=on`)

| Tool | What it does |
|---|---|
| `create_notebook`, `create_section`, `create_section_group` | Names checked against Microsoft's limits (notebook 128 characters without `?*\/:<>|'"`, section and section group 50 without `?*\/:<>|&#'%~`). |
| `list_section_groups` | Of one notebook, of one section group, or all. Pages. |
| `list_notebook_sections` | Now also takes `section_group_id` instead of `notebook_id`. |
| `copy_page_to_section` | Starts an asynchronous copy; returns an `operationId` when Graph names one. |
| `get_onenote_operation` | The copy's status and, once complete, the new page's id. |
| `delete_page` | No undo through Graph. |

## Guest tenants (opt-in, `M365_MCP_GUEST_TENANTS`)

One connector, one sign-in. When `M365_MCP_GUEST_TENANTS` names the tenants
you are a B2B guest in, every file, SharePoint, Teams, Planner and OneNote
tool gains an optional `tenant` argument:

- the SharePoint/OneDrive read tools (`M365_MCP_SHAREPOINT=read`), including
  lists, list items and site pages;
- the file writes, Excel, conversion and file lifecycle tools
  (`M365_MCP_FILES_WRITE=on`);
- list item writes and site pages (`M365_MCP_SHAREPOINT_WRITE=on`);
- `search_files` (`M365_MCP_SEARCH=on`);
- the Teams reads (`list_chats`, `list_chat_messages`, `chats_unread_summary`,
  `list_joined_teams`, `list_channels`, `list_channel_messages`,
  `list_channel_replies`), always; `teams_digest` instead takes a `tenants`
  list and reads every tenant named (all of them by default) in one call;
- every Teams write, member list, chat triage and chat edit tool
  (`M365_MCP_TEAMS_WRITE=on`): a chat read-state write names your guest
  object and that tenant's id;
- every Planner tool (`M365_MCP_PLANNER=on`);
- every OneNote tool (`M365_MCP_ONENOTE=on`), with `group_id` or `site_id`:
  a guest has no OneNote of their own there, so a call without one is
  refused.

`tenant` is `home` (the default, same as omitting it) or one of the
configured aliases. A call naming a guest tenant runs with **your own guest
access in that tenant** and its result carries `tenant` and `tenantId`. Mail,
calendar, contacts, To Do, meetings and transcripts, presence, directory and
every other tool stay in the home tenant, and refuse a `tenant` argument
rather than ignore it: a guest has no mailbox or calendar in another tenant.
Delegate routing (`/users/{principal}`) is refused in a guest tenant.

`list_tenants` shows, for you, each tenant's alias, id and state:
`connected`, `consentRequired` (with the `adminConsentUrl` to send to that
tenant's administrator), `signInRequired`, `notAGuest` or `notTriedYet`.

**What each guest tenant's administrator does, once.** Open the URL
`list_tenants` returns as `adminConsentUrl` (or the error a tool returns), sign
in as an administrator of that tenant and accept. It has this shape:

    https://login.microsoftonline.com/<tenant id>/v2.0/adminconsent
      ?client_id=<M365_MCP_CLIENT_ID>
      &scope=https://graph.microsoft.com/User.Read
             https://graph.microsoft.com/Files.Read.All
             https://graph.microsoft.com/Sites.Read.All
             https://graph.microsoft.com/Chat.Read
             https://graph.microsoft.com/Team.ReadBasic.All
             https://graph.microsoft.com/Channel.ReadBasic.All
             https://graph.microsoft.com/ChannelMessage.Read.All
             [https://graph.microsoft.com/Files.ReadWrite.All   with M365_MCP_FILES_WRITE=on]
             [https://graph.microsoft.com/Sites.ReadWrite.All   with M365_MCP_SHAREPOINT_WRITE=on]
             [the TEAMS_WRITE_SCOPES                           with M365_MCP_TEAMS_WRITE=on]
             [Tasks.ReadWrite, Group.Read.All                 with M365_MCP_PLANNER=on]
             [Notes.ReadWrite.All                             with M365_MCP_ONENOTE=on]
      &redirect_uri=https://m365-mcp.example.net/oauth/callback
      &state=adminconsent

It asks for exactly those delegated permissions, not the home registration's
whole list. Depending on that tenant's settings their administrator may also
have to allow the app (your client id) in their cross-tenant access settings
(B2B collaboration, inbound, Applications) and trust the tenant's MFA; if their
Conditional Access wants MFA in their own tenant, the tool error carries a
one-time sign-in link instead (below).

**How the server gets a guest token.** It keeps, in memory only, the newest
home refresh token it relays to your AI client (it is the OAuth proxy in
between), and redeems it at the guest tenant's authority, which Microsoft
documents refresh tokens as allowing. After a server restart it holds nothing
until your client next refreshes (within about an hour) or you reconnect the
connector; a guest call says exactly that. When the guest tenant needs an
interactive sign-in, the error carries
`https://m365-mcp.example.net/oauth/guest?ticket=…`: open it, sign in, call
again. The link works once, for 15 minutes, and only binds if the account that
signs in is yours.

A guest has no OneDrive of their own in another tenant, so a tool that would
default to "your own OneDrive" refuses without a `drive_id` there.

## Reading calendars

`list_events` queries the signed-in user's default calendar view. It returns
overlapping single events, occurrences and exceptions, not only events whose
start falls inside the window. `list_calendars` enumerates the user's calendars;
it does not make `list_events` query every shared calendar.

Both lists preserve `items` and add `complete`, `next_link`, counts and coverage.
Follow the existing opaque `nl_…` handle until `complete` is true, even after a
short or empty page. For `list_events`, pass the first result's `window.start`
and `window.end` on every continuation. This also freezes its default seven-day
window. An input datetime without an offset is UTC, matching Graph's existing
contract; the returned window is explicit UTC. `time_zone` sets the zone the event
times come back in (UTC without it); repeat it on every continuation. Handles remain bound to the signed-in tenant/subject, tool and window;
they expire in an hour and do not survive a restart. An unsafe Graph next-link
leaves `complete: false` with an explanation, never a false end-of-results.

Both event methods preserve supplied Graph identity, recurrence, `originalStart`,
attendee status, cancellation and RSVP fields. Absent fields remain absent,
explicit null remains null, and neither becomes false or an empty attendee list.
`reminderMinutesBeforeStart` is there only when the reminder of the event is on;
for an all-day event it counts from midnight.
`showAs` says how others see the time, such as `busy` or `oof`; `create_event` and
`update_event` set it with `show_as`.
`hideAttendees` can limit the participants visible to the caller. Attendee names
are sandboxed and addresses validated. Microsoft join links are validated by
the existing host policy; a rejected link sets `linkRejected`.

Use `get_event` for invitation text. It uses the existing HTML-to-text and
sandbox handling, capped at 40,000 Unicode characters with `bodyTruncated` and
`bodyOriginalChars` (visible text after HTML stripping, not raw HTML length).
A truncated body is not a complete invitation. Inline images,
attachments, dial-in details and non-Microsoft links are not added by this repair.
These reads require no new grants and expose no calendar writes. Contract sources:
[Graph event](https://learn.microsoft.com/en-us/graph/api/resources/event?view=graph-rest-1.0)
and [calendarView](https://learn.microsoft.com/en-us/graph/api/calendar-list-calendarview?view=graph-rest-1.0).

## Reading Teams

**Every one of the six pages, and none of them is a snapshot.** A result carries
`items`, `next_link`, `complete`, `scanned_count`, `returned_count` and, when
there is something to say, a `coverage` object. `complete: true` means the end of *the requested traversal*
was reached — never that the answer is a full picture of the tenant. Keep
calling with `next_link` until it is true. `coverage` names only what the page
leaves out; its `traversal` appears only when Graph has more that cannot be read,
and its `window` repeats a given `start` and `end`. A message has only the
fields that have a value.

`next_link` is a short handle (`nl_` and 24 hex characters) that this server
issued, not Microsoft Graph's `@odata.nextLink`. The link Graph sent stays on
the server and is followed exactly as Graph supplied it. Pass the handle back
unchanged, with the same identifiers and the same `start`/`end`: it continues
only the traversal and the signed-in user it was issued for. It lasts an hour
and does not survive a restart, and a refused handle always means calling
again from the first page. Graph links are not accepted as `next_link`,
because a model that copies one back alters it easily and Graph then answers
`400 ParsingFailed`.

    list_chats  ->  list_chat_messages(chat_id, start, end)
    list_joined_teams  ->  list_channels(team_id)
        ->  list_channel_messages(team_id, channel_id)      # roots only
        ->  list_channel_replies(team_id, channel_id, message_id, start, end)

**Covering a window in a channel takes both message tools.** Graph orders a
channel's roots by the last modification of the *whole reply chain*, so a thread
opened years ago can be the most recently active one. `list_channel_messages`
therefore returns every root, however old, and reads no replies at all; the
replies under each root come from `list_channel_replies`.

`start` and `end` are RFC 3339 and bound a half-open `[start, end)` window on
`lastModifiedDateTime`. It is applied **here, page by page**, not as a Graph
`$filter`: a `gt` filter would drop a message written at exactly `start`, and a
continuation would stay bound to the first call's filter. So a page can come
back with `returned_count: 0` and `complete: false`, which means *nothing on
this page, keep going* — not *nothing*. An unparseable date is refused rather
than quietly ignored, and a message whose own timestamp cannot be read is kept
and flagged rather than dropped.

`chats_unread_summary` is unchanged: it filters to unread and exposes only one
page. The page cap hid later chats; the unread filter separately hid already-read
activity. `list_chats` removes both coverage limitations.

**Delegated permissions, per tool.** `Chat.Read` for the chat tools,
`Team.ReadBasic.All` for joined teams, `Channel.ReadBasic.All` for channels and
`ChannelMessage.Read.All` for channel posts and replies — or a consented
superset of any of them. No tool gates on a `scp` string: Entra returns the
whole consented set for the resource whatever is requested, so a per-tool scope
check would be testing the wrong thing. A tool without the consent behind it answers with Graph's own 403,
surfaced as a refusal naming permissions.

**Not covered, and said out loud rather than returned as empty.** A team reached
only through a shared channel is not a joined team and is absent from
`list_joined_teams`. Meeting *chats* are ordinary chats and are read. Online
meeting transcripts (as text) and recording metadata are read by the meetings
family (`M365_MCP_MEETINGS=on`, see *Meetings* above). **Not implemented, and
not queried:** the transcripts and recordings of **ad hoc calls**, which have a
delegated get-by-id but no delegated way to learn a call's id, and **call
records**, which support no delegated permission at all. Treat those as
unsupported, never as checked-and-empty.

**Read-only by default, and the reason is the tool list rather than the
scopes.** With every switch off there is no draft, send or mark-read tool, and
the request carries no `Mail.ReadWrite`, `Mail.Send` or any write scope. Every
write is opt-in, and each switch adds its own scopes.

**A token can do more than this server asks for.** Entra returns every
permission consented on the app registration, whatever is requested. To take a
capability away from the tokens, remove its permission from the registration.

## Teams digest

`teams_digest` exists because a morning briefing that reads Teams one chat at a
time, in every tenant, runs out of tool calls. One call returns every chat and
joined-team channel with messages **created** after `since`, per tenant, each
with its new messages: sender, time, text with HTML stripped (cut at 1500
characters, `bodyTruncated` says so), mentions, attachment names and a link.

    teams_digest(since, tenants?, cursors?, include_channels?, max_messages?)
        -> {tenants: [{tenant, status, cursorStatus, conversations, deferred,
                       errors, coverage}], cursors: {home: "nl_…", fabrikam: "nl_…"},
            returnedMessages, truncated}

What it asks Graph, per tenant (all tenants at once):

1. `GET /me/chats?$expand=lastMessagePreview&$orderby=lastMessagePreview/createdDateTime desc&$top=50`,
   page by page until a page ends at or before the oldest floor (at most four
   pages). A chat whose last message is newer than its floor is read.
2. `POST /$batch`, at most 20 requests each, of
   `/me/chats/{id}/messages?$top=50&$orderby=lastModifiedDateTime desc&$filter=lastModifiedDateTime gt {floor} and lastModifiedDateTime lt {upper}`.
   A message created before the floor but edited or reacted to since is not
   news and is only counted (`olderMessagesUpdated`); deleted and system
   messages are counted too (`skippedSystemOrDeleted`).
3. With `include_channels` (default true): `/me/joinedTeams`, every team's
   channels in `$batch`, and every channel's
   `/teams/{t}/channels/{c}/messages/delta` in `$batch` (at most 100 channels
   and three delta pages per channel per call; channels not read for longest
   come first, and `truncated` is true with a note while some are still
   unread). Delta returns thread roots, so
   a reply under an older root is not in the digest; `list_channel_replies`
   reads it.

**Resume.** `cursors` is one `nl_…` handle per tenant; pass the object back
unchanged on the next call. Graph has **no delegated delta for chat messages**
(`/chats/getAllMessages` and `/users/{id}/chats/getAllMessages` are
application-only), so a chat resumes from a watermark: the start of the last
run less two minutes (a message written just before the run may not be listed
yet), and a per-chat floor where that differs. A channel resumes from the
`@odata.deltaLink` (or the `@odata.nextLink` it stopped at) that Graph returned,
with a created-after floor beside it; an expired delta link starts that channel
again from its floor. All of it is kept server-side for seven days, bound to
the tool, the tenant and the signed-in user. A restart, an expired handle or
somebody else's handle is not an error: that tenant starts from `since` and
`cursorStatus` says why. `since` is always a lower bound, so it can narrow a
resumed digest but never widen it.

**The cursor only moves past what was returned.** The answer is capped at
`max_messages` (50 to 500, default 200) and about 384 KB, filled newest
activity first with whole conversations. What does not fit is listed under
`deferred`, keeps its old floor and comes back on the next call. Every page of a
chat's new messages is read: Graph's `@odata.nextLink` is followed inside the
batches (one `$batch` round per page depth, at most 20 pages per chat), so a
chat's messages are complete since its floor and `pagesRead` says how many
pages that took. A chat or channel too large to ever fit under the cap is returned oldest
first as far as it fits (`partial: true`, `notYetReturned`, and an entry under
`deferred`); its floor moves to the last message returned, cut between two
distinct creation times, and the rest comes on the next call. A chat with more
than 20 pages is under `errors` with a `remainder` for `list_chat_messages`
and its floor does not move; so is, for `list_channel_messages`, a channel that
can never fit and still has unread pages. A channel stopped at a delta `nextLink` keeps
that link and its old floor, so the pages after it are not skipped. A chat or channel whose read
failed is under `errors` and keeps its floor. A tenant that fails as a whole
(a guest tenant needing consent or a sign-in) reports `status: error` with the
consent or connect link, and its incoming cursor is returned unchanged.

**Throttling.** A 429 on the `$batch` POST goes through the Graph client's
retry budget. Graph also throttles single requests *inside* a batch that
itself answered 200; those, and only those, are re-sent after the longest
`Retry-After` they named, at most twice and within ten seconds. Past that the
conversation is under `errors` with `retryAfterSecs` and keeps its floor.

**Delegated permissions.** `Chat.Read` (chats and chat messages),
`Team.ReadBasic.All` (joined teams), `Channel.ReadBasic.All` (channels) and
`ChannelMessage.Read.All` (channel delta), the same as the existing Teams
reads; no new scope. A guest tenant asks for the same four
(`GUEST_TEAMS_READ_SCOPES`).

**Not observed against Graph.** The request shapes are from Microsoft's v1.0
reference and pinned by transport tests against a stub; in particular, that
Graph keeps `$orderby` on the chats continuation and accepts the two-bound
`$filter` on chat messages inside `$batch` has not been seen live here.
