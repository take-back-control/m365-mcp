# Changelog

All notable changes to m365-mcp. Format: [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [0.16.0] - 2026-12-23

### Before you upgrade

- Set `M365_MCP_TENANT_ID` to your Directory (tenant) GUID. It is required and has no default.
- If you set `RUST_LOG`, add `rmcp=warn,rmcp::service=error`; without it the MCP SDK logs client names and tool error text, which can contain addresses and phone numbers.
- Pull the image from `ghcr.io/take-back-control/m365-mcp`.
- If you run `deploy/smoke.sh`, set `HOST`, and `EDGE_IP` if you want to pin the address.

### Security

- Updated the MCP and token libraries (rmcp 3.9, jsonwebtoken 10.4) to versions without known vulnerabilities.
- The default log filter keeps the MCP SDK's client names and tool error text out of the log.
- `/token` no longer logs an unsupported `grant_type` value.
- An id of `.` or `..` is refused; `delete_task` could address the whole list with it.

### Changed

- Tool arguments that do not match the input schema return a tool error that the model can read, instead of a JSON-RPC error.
- A `/mcp` POST without a session that is not `initialize` gets 400 instead of 422 (404 for `server/discover` with the `_meta` keys of protocol 2026-07-28, so that clients fall back to `initialize`), and a malformed `Origin` gets 403 instead of 400.
- `sharepoint_read_file` returns bytes over 256 KiB in parts of at most 512 KiB (`part`, `nextPart`), like `download_attachment`.
- `update_event` refuses to replace the body of an online meeting, which would remove its join details.
- `move_message` no longer returns `previousId`, because a moved message keeps its id.
- The tool list is smaller: input schemas no longer carry `$schema` and `title`, and some descriptions are shorter.
- The error for `M365_MCP_SHAREPOINT=write` names the two switches for writes, `M365_MCP_FILES_WRITE` and `M365_MCP_SHAREPOINT_WRITE`.
- A Microsoft Graph 403 is reported with Graph's own message and the possible causes.

### Fixed

- A client that disconnects while the server fetches Entra's signing keys no longer blocks other sign-ins for a minute, and the held keys stay in use for up to two hours when Entra does not answer.
- On SIGTERM the server stops after at most 8 seconds, even with an open event stream.
- A refused bearer always logs its reason, also when Entra or Graph did not answer (503).
- A Microsoft Graph response that breaks off is an error (reads are retried first) instead of an empty result; `/token` answers 502 when Entra's response breaks off.
- HTML with very many style blocks, table cells or unclosed tags no longer keeps the server busy for seconds.
- Text from HTML keeps lines and table cells apart, and all HTML entities are decoded, also in links and meeting transcripts.
- `get_draft` and `update_draft` recognise quotes from Apple Mail, Thunderbird and Gmail, and a closing block of `>` lines in plain text; `suspicious` also covers the draft's own text.
- `add_draft_attachment` no longer makes the agent's own draft look edited, and returns its new `changeKey`.
- The draft and event tools now say that they write to your own mailbox and calendar, or to the principal's if you are a configured delegate.
- `search_messages` keeps quoted phrases, documents its filters and says when more messages matched than it returned.
- `download_attachment` checks the type and size before it downloads anything.
- `teams_digest` no longer skips the messages of a team whose channel list failed. It returns a channel larger than the cap in steps, or names it under `errors` when it has more new messages than one call can read.
- Teams messages list the ids of their inline images in `hostedContentIds`, for `get_message_hosted_content`, and keep emoji.
- `list_recent_meeting_transcripts` lists for each occurrence of a series only its own transcripts.
- `get_presence` answers `found: false` for a name the directory does not know instead of failing for everyone.
- `sharepoint_read_file` keeps repeated cells and rows of OpenDocument spreadsheets and non-breaking hyphens in Word files.
- `list_item_permissions` lists the people a sharing link was granted to in `linkGrantedTo`.
- `cancel_upload_session` no longer reports a finished upload as cancelled.
- `update_site_page` says that images, links and other web parts are removed when `sections` is passed.
- `update_planner_task_details` no longer resets the card preview when it sets the description.
