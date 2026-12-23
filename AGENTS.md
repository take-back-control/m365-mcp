# m365-mcp

Rust (`axum` + `rmcp`) streamable-HTTP MCP server for Microsoft Graph. It signs
people in through an OAuth proxy in front of Entra and calls Graph with their
own token. Setup is in `docs/setup.md`, the tools in `docs/tools.md`.

## Verification

```sh
export RUSTFLAGS=-Dwarnings
rustup run 1.93.0 cargo fmt --all --check
rustup run 1.93.0 cargo clippy --all-targets --all-features --locked -- -D warnings
rustup run 1.93.0 cargo test --all-features --locked
cargo deny check
```

- CI, `rust-version` and the Dockerfile use the same toolchain. Change them
  together.
- For a Clippy lint newer than 1.93, write
  `#[allow(unknown_lints, clippy::the_lint)]`.
- `rmcp` and `rmcp-macros` are both pinned to `=3.9.0`; other combinations do
  not compile.
- An advisory ignore goes into both `deny.toml` and `osv-scanner.toml`, with a
  reason. For a crate feature, prove that it is absent with `cargo tree -e features`.

## Tests

- Test a tool through a real MCP session against a stub Graph (the harness is in
  `teams.rs`), and assert on the request sent and the result received. A test of
  a helper stays green when the tool stops calling it.
- In-process requests to the transport need a `Host` header.
- The recording stub answers 413 to bodies over 2 MB, so a size limit above that
  needs its own stub.
- `PartCache` statics are shared by all tests. Use ids no other test uses.
- Take claim and response shapes from a real token or answer, not from an issue
  text. Build test tokens in the test: GitHub blocks a push that contains one.

## Tokens

- A client's bearer is a Microsoft Graph token. Its header has a `nonce` and only
  Graph can verify it, so `validate` sends it to `introspect`, which calls
  `GET /me`. A token without a nonce must be issued for this server and is
  verified locally. Do not refuse tokens with a nonce: that blocks every sign-in
  (`validate_routes_a_graph_token_to_introspection_not_to_the_signature`).
- Graph's answer does not prove which application a token was issued to.
  `client_is_bound` does, and it fails closed
  (`a_live_token_from_another_application_is_refused_despite_a_200`).
- All checks that need no network run before Graph is asked. Claim checks belong
  in `authorize` and `authorize_graph`.
- An accepted answer is cached for 60 seconds. That is how long a revoked token
  can keep working.
- In a Graph token `upn` can be the only claim that names the user, so
  `M365_MCP_ALLOWED_SUBJECTS` has to match it. An empty list admits everyone in the
  tenant; the server warns at start and `/health` says so.
- `M365_MCP_TENANT_ID` must be the GUID. With a domain the tenant check would not run.
- Accepted audiences and accepted client ids are separate lists. The registration
  client id is never an audience.
- Every refused bearer logs its reason (`a_rejected_bearer_says_why_in_the_log`),
  and so does every other 4xx. Never log a token, code, query string or body.

## OAuth proxy

- The refresh request carries no `scope`. With one, a scope that is not consented
  yet would end every live session (`the_refresh_form_carries_no_scope`).
- One scope without consent can refuse every new sign-in. Consent first, then
  switch the family on or release the new scope.
- The scopes in `config.rs` decide which sign-ins succeed, not what a token can
  do: Entra returns everything consented for Graph. A write tool can therefore
  work without its scope being listed. Add or remove a tool and its scope together.
- `/register` never sends `client_secret_expires_at`: clients would then expect a
  secret. The metadata includes `jwks_uri`, which OpenID Discovery requires.
- Client callbacks belong in the allowlist here, never in Entra. They match
  exactly, except that `http` loopback entries accept any port (RFC 8252 §7.3).

## Tool results

- Return results only through `structured`. `structuredContent` must be an object;
  clients refuse an array while the server still answers 200.
- One result is one SSE event and carries its content twice. The MCP Python SDK
  refuses events over 1 MiB, so return bytes as embedded resources in parts of at
  most 512 KiB and long text in windows. Measure with `call_raw`.
- Text that someone else wrote (subjects, names, file names, previews, bodies) goes
  through `Untrusted`. Validate ids and links instead of wrapping them. Read
  `suspicious` and `link_rejected` after the last field.
- A description names the wrapper exactly when the tool emits it
  (`every_tool_that_emits_a_wrapper_says_so_in_its_description`).
- Project named fields only. Graph items can contain `@microsoft.graph.downloadUrl`,
  which is a credential. So is an `uploadUrl`: it never leaves the server, gets no
  bearer, and errors drop it with `without_url()`.
- A bounded parameter has its range and default in the schema; a value out of range
  is clamped and noted (`every_top_parameter_advertises_its_range_and_default`).
- Never report a partial answer as complete. An unreadable response is an error, a
  page with more to come says `complete: false`, and an unreadable date keeps the
  item.

## Paging

- Callers get a short `nl_` handle, never Graph's link: models change long links.
  A handle is bound to the tool, its arguments and the user, and lives in memory
  for one hour; delta links for seven days.
- Follow a continuation only on the route it was issued for. Graph spells some of
  them differently (`/me/chats` becomes `/chats`), so list every accepted route.
- An event id can contain `/`. Compare the decoded route and send the encoded one.
- `$orderby` applies before `$top`. In Sent Items sort by `sentDateTime`.
- Listing attachments without `$select` downloads their bytes.
- Apply a time window here, not with `$filter`: Graph's `gt` drops the first instant.
- Channel messages and their replies are two separate lists.

## Requests to Graph

- The Graph client follows no redirects. Downloads from a pre-authenticated URL go
  through `download_preauthenticated`, which checks the host and sends no bearer.
- Reads are retried and wait exactly as long as `Retry-After` says, or fail when
  that is over 8 seconds. Use `post_for_read` for a POST that only reads.
- Writes are sent once. After a 5xx the outcome is unknown: say so and where to look.
- Read before a guarded write, then send `If-Match`. A 412 is a refusal, not a retry.
- Check a caller's URL or path as raw text before parsing: `Url::parse` resolves
  `..` and `%2e%2e`.
- Use `checked_` arithmetic on a caller's date. The release build aborts on a panic.
- For the same reason documents are parsed in a child process
  (`extract::extract_text`), never in the server.

## Whose data

- `acting_for` is the only builder of a `/users/{id}` mailbox path, always for the
  configured principal. Writes go through `writing_for`, reads through
  `reading_for`. A tool never takes the principal as an argument.
- Teams, To Do, Planner, OneNote, meetings, presence, files, rules and mailbox
  settings are always the signed-in user's own: Graph has no delegate route to them.
- Where Graph documents only `/users/{id}/…` for the user's own data, take the id
  from `GET /me`.
- Every tool has exactly one routing class
  (`every_tool_on_the_shared_endpoint_is_classified_for_routing`).
- Graph lets a Teams administrator into teams they never joined. Check
  `/me/joinedTeams` before every channel write and member list.
- A person approves writes in the client, not here. The server only sets the hints,
  and some calls that mail people or cannot be undone require a flag.
- A guest tenant's token works only for tools with a `tenant` argument. Code that
  names the tenant reads `GuestScope`, not `EntraIdentity`.

## What writes refuse

- SharePoint and OneNote pages and automatic replies take plain text, escaped before
  it becomes HTML.
- Sharing links are never anonymous, and the scope is always sent.
- An inbox rule cannot forward, redirect or delete permanently. Changing an existing
  rule checks what it already does.
- Excel formulas need `allow_formulas` and cannot reach outside the workbook.
- A draft is changed only while its marker and `changeKey` match. Mail clients may
  save a draft as a new one; `draft_ledger.rs` finds the successor, and only when
  the old draft is gone.

## Adding a tool or family

- Declare `pub const FAMILY` in the module and add it to `family::registered`. A tool
  that is always on goes into `routed()`.
- Give it a row in `EXPECTED_HINTS`, in the README table and in `docs/tools.md`.
- Clients list tools when they connect. Reconnect before testing a new one.

## Not checked against Graph

Most request shapes come from Microsoft's v1.0 pages and were never sent to a real
tenant: SharePoint and OneDrive, scheduling, rooms, mail triage, search, presence,
Planner, OneNote, file and list writes, profile, and guest tenants. Unknown
continuation links are refused with `complete: false`. Check such a shape with a
real answer before you build on it.

## Releases

Set the version in `Cargo.toml`, add its `CHANGELOG.md` section and push a
`vX.Y.Z` tag on `main`. The Release workflow scans, publishes and signs the image
and creates the GitHub release. CI on branches never pushes an image. Require the
`cargo` job on `main`, not `container`, which is skipped when `cargo` fails.
