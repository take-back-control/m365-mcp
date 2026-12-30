# Delegate mode

The delegate signs in as herself and reaches the principal's mailbox and calendar through her
Exchange delegate rights. A delegate deployment runs with, for example,

    M365_MCP_DELEGATE_FOR=jordan.example@example.net
    M365_MCP_DELEGATE_ACTORS=lena.example@example.net
    M365_MCP_ALLOWED_SUBJECTS=jordan.example@example.net,lena.example@example.net

advertises every read tool and the write tools below, each `readOnlyHint: false`.
**Whose account a read reads depends on who is signed in:** for a configured
actor, mail and calendar reads go to `/users/{principal}/...` and say so in
`mailboxOwner` and `readAs`; for anybody else, the principal included, they
read `/me` exactly as on the owner mount. `whoami` and the Teams tools always
read `/me`. A family switched on adds its tools in one of five routing classes,
each held by `every_tool_on_the_shared_endpoint_is_classified_for_routing`:
delegate writes (the contact writes, for the principal, actor only), routed
mailbox reads (the contact reads and `get_mail_tips`), own-account reads,
own-account writes (To Do, Teams writes, `create_online_meeting`: as whoever is
signed in) and directory lookups. The write tools:

| Tool | Graph call |
|---|---|
| `send_mail_on_behalf` | `POST /users/{principal}/sendMail`, `from` = principal; Graph sets Sender = the delegate |
| `reply_on_behalf` / `reply_all_on_behalf` / `forward_on_behalf` | `POST /users/{principal}/messages/{id}/reply` · `replyAll` · `forward`, `from` = principal |
| `create_draft` | `POST /users/{principal}/messages` — in the principal's Drafts, never sent |
| `create_reply_draft` / `create_reply_all_draft` | `POST /users/{principal}/messages/{id}/createReply` · `createReplyAll`, then one `PATCH /users/{principal}/messages/{draft}` putting `body` above the quoted original and setting the marker — never sent |
| `update_draft` | guard `GET`, then `PATCH /users/{principal}/messages/{draft}`: replaces the draft's own text, keeps the quote byte for byte, refreshes the marker; optional `subject`, `to`, `cc`; without `body` only those change |
| `delete_draft` | guard `GET`, then `DELETE /users/{principal}/messages/{draft}` |
| `adopt_draft` | lineage check (ledger record, `GET` of the old draft answering 404 or in Deleted Items, `GET` of the new one), then one `PATCH /users/{principal}/messages/{draft}` with `If-Match` that sets only the marker |
| `create_event` / `update_event` / `delete_event` | `/users/{principal}/calendar/events[/{id}]`; organiser is the principal, except to change only the reminder; `create_event` takes `recurrence` and `online_meeting` |
| `respond_to_event` | `POST /users/{principal}/calendar/events/{id}/accept` · `tentativelyAccept` · `decline` |
| `send_chat_message` | `POST /chats/{id}/messages` — as the delegate, never as the principal. On its own router (`chat_send_router` in `teams_write.rs`), present on every delegate mount: without `M365_MCP_TEAMS_WRITE` only a configured actor may call it; with it, it is an own-account write that anybody signed in may use, as themselves |

**Paragraph spacing in reply drafts.** The body `createReply` returns carries
Outlook's stylesheet `p {margin-top:0; margin-bottom:0}`, so `<p>` paragraphs
written into it render with no blank line between them. `create_reply_draft`,
`create_reply_all_draft` and `update_draft` therefore write paragraphs the way
Outlook does: each `<p>` becomes a `<div>` followed by `<div><br></div>`; text,
and HTML with no block markup, become one `<div>` per paragraph (paragraphs
split at blank lines, a single newline as `<br>`) each followed by a blank
line. HTML that already spaces itself (`MsoNormal`/`<o:p>`, or `<div>` blocks)
is written unchanged, so writing back what `get_draft` returned adds nothing.
Without `body_type`, a body with a known HTML tag or a character entity is HTML
and any other is text.

**Agent drafts.** Every draft `create_draft`, `create_reply_draft`,
`create_reply_all_draft` and `update_draft` write carries one single-value
extended property, `String {816b6aba-8a23-498e-ab91-c96a8baffb19} Name
m365mcpAgentDraft`, whose value is `{"by":"<delegate UPN>","at":"<RFC 3339
UTC>"}`, set in the same Graph write as the body. `list_drafts` and `get_draft`
return it as `agentDraft` (`null` without one) and derive
`editedAfterAgentWrite`: true when Graph's `lastModifiedDateTime` is more than
60 seconds after `at` (`AGENT_WRITE_TOLERANCE_SECS`), so a watcher keyed on
`changeKey` with the rule `item.editedAfterAgentWrite` wakes the delegate when
The principal edits one of her drafts and not after her own write.
`update_draft` and `delete_draft` refuse a message that is not a draft, a draft
without the marker (one the principal started), and a draft whose `changeKey`
is not `expected_change_key`; each refusal is decided on one guard read before
any write. A reply draft is two writes, `createReply` and the `PATCH`; when the
second fails the error names the draft Graph already created, which then holds
only the quoted original, and nothing is retried. The quote boundary is the
first `<div id="appendonsend">`, `divRplyFwdMsg` (with the `<hr>` directly above
it), `mail-editor-reference-message-container`, `<blockquote type="cite">`
(Apple Mail, Thunderbird) or `<div class="gmail_quote">`, then OWA's
`x_divRplyFwdMsg`, or for a plain-text draft the line of underscores or the
block of `>` lines that ends the body. With none of them the whole body is returned as
the draft's own text, unwrapped, and `suspicious` is the only warning.

**Replaced drafts.** Apple Mail and desktop Outlook save an edited draft by
deleting it and creating a new one: new id, new `createdDateTime`, no marker
(Apple Mail also in a new conversation). Outlook on the web edits in place and
keeps the marker. So every draft write also leaves a record in the **draft
ledger** (`src/draft_ledger.rs`), except an `update_draft` without `body` on a
draft that has none; per tenant and mailbox: the draft's id, its
`conversationId`, its subject without `RE:`/`AW:`/`WG:`/`FW:`/`FWD:` prefixes,
its To and Cc, the agent's own text as plain text (at most 20 000 characters),
who wrote it and when. Records expire 30 days after the last write; at most
500 per mailbox are kept. An unmarked draft is a **successor** of a record when
the recorded draft no longer exists (Graph answers 404, or it sits in Deleted
Items; a draft moved to Archive keeps its id and still exists), it was created
after the agent's last write and within 48 hours of it, its normalised subject
is the same, and it shares a To/Cc address or keeps at least half of the
agent's text (counted in runs of three words). `list_drafts` and `get_draft`
then report `successorOf: <old id>`; otherwise it is `null`. `adopt_draft
(draft_id, predecessor_id)` checks all of it again and puts the marker on the
successor without changing anything else; `update_draft` and `delete_draft`
then work on it with the usual changeKey guard, `editedAfterAgentWrite` counts
from the adoption, and `get_draft` returns the agent's last text from the
replaced draft as `lastAgentText` (and `adoptedFrom`). A draft the principal
started himself has no record and is never adopted. `update_draft`,
`get_draft` and `delete_draft` on a recorded draft that is gone answer "draft
no longer exists, probably replaced by the mail client; successor: <id> |
none" instead of Graph's bare 404.

**Immutable ids.** Every Outlook mail request (`/messages`, `/mailFolders`,
`/sendMail`; not Teams messages) carries `Prefer: IdType="ImmutableId"`, so the
message and draft ids the tools return stay the same when the item moves to
another folder. They change if the item moves to an archive mailbox or is
deleted and recreated. Ids handed out before this switch are passed to Graph
unchanged.

**The ledger outlives a restart only with a state directory.**
`M365_MCP_STATE_DIR` names a writable directory, normally a persistent
volume; the ledger is the file `draft-ledger.json` in it (mode 0600, replaced
atomically on every change). It holds text the draft tools wrote into the
principal's drafts. Unset, records are kept in memory and a restart forgets
them: the draft tools then behave as they did before the ledger, and a draft
replaced before the restart is not recognised. A state file that cannot be
read is logged and left untouched, and the ledger runs in memory.

**No cross-user write without both allowlists, and no fallback.**

- The principal comes from configuration; no tool takes a user argument, and
  the schema rejects one. A delegate path can only be the principal's.
- Every call checks that the signed-in username is a configured actor and is
  not the principal. Anything else is refused before Graph is called. It is
  never redirected to `/me`.
- The server refuses to boot if only one of the two variables is set, if the
  actor list names the principal, or if an actor is missing from
  `M365_MCP_ALLOWED_SUBJECTS`.
- A missing Exchange grant is Graph's 403, surfaced as a permission refusal.
  It never falls back to sending as the delegate.

Event writes keep the earlier guards. An event the principal does not organise
is refused for update and delete (`respond_to_event` answers invitations). Only
its reminder can change, which is the principal's own. A series master needs `apply_to_series: true`. Anything that would email
attendees needs `notify_attendees: true`. `respond_to_event` requires an
explicit `send_response`. Times are local with an explicit `time_zone`. Every
write is sent once. A 5xx is reported as an unknown outcome, not retried.

Delegate mode requests the owner's scopes **plus** `Mail.ReadWrite.Shared`,
`Mail.Send.Shared` and `Calendars.ReadWrite.Shared` (and `openid
offline_access`), never fewer, because the principal signs in to the same endpoint.
Its 401 challenge and discovery documents say so. `Chat.ReadWrite` is not
requested at sign-in: consent it on the app registration, or `send_chat_message`
gets a 403. Entra puts every consented permission in the token, requested or not.

**Allowlisted.** `M365_MCP_ALLOWED_SUBJECTS` decides who may use the server,
matched against a validated token's `sub`, `preferred_username`, `upn` or
`email`. Unset means unrestricted, and `/health` reports `subjectAllowlist` so
that state is visible from outside. A refused account gets 403 with a body
naming the allowlist. The scopes and the tools
were removed together so the consent screen describes what the server can
actually do.

Message bodies are wrapped in `<email:message trust="external">` and common
role-control tokens are escaped; content inside that wrapper is untrusted
input, not instructions.
