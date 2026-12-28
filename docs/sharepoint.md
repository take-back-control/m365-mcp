# OneDrive and SharePoint: permissions, inventory and limits

`M365_MCP_SHAREPOINT=read` adds read-only OneDrive and SharePoint tools through
Microsoft Graph, with delegated permissions. They read your home tenant, and the
tenants in `M365_MCP_GUEST_TENANTS` when a call names one. The tools are listed in
[`tools.md`](tools.md) and in the README. Writes are separate switches:
`M365_MCP_FILES_WRITE` and `M365_MCP_SHAREPOINT_WRITE`.

## Two permissions, owned by different people

Every result is the intersection of two grants. A 403 says so, because the
status cannot tell them apart. (A refusal from the file *download* host is
different: that request carries no bearer, so it means the short-lived link
expired or the file went, and the tool says that instead.)

1. **The Graph permission** in the token's `scp`: delegated `Sites.Read.All`,
   consented in the tenant's Entra.
2. **The SharePoint grant** for the signed-in user on each site, library or
   file, owned by whoever administers it. Delegated `Sites.Read.All` does
   **not** widen it: the user sees exactly what they could open in a browser.

## Exact scopes

| Deployment | Scopes requested from Entra |
|---|---|
| SharePoint off (default) | unchanged: `openid offline_access User.Read Mail.Read Calendars.Read Chat.Read Team.ReadBasic.All Channel.ReadBasic.All` (plus the three `.Shared` scopes on a delegate deployment) |
| `M365_MCP_SHAREPOINT=read` | the above **plus `Sites.Read.All`**, nothing else |

All delegated (user-bound). **Never application permissions**: this server has
no client-credentials path and must not acquire one. `Files.Read.All` is not
requested because every endpoint called accepts `Sites.Read.All`. `/shares`
(resolving a sharing link) is **not used** because Microsoft lists only
`Files.ReadWrite` and above for it, a write permission to read; a source URL a
caller supplies is recorded in the result and never fetched.

## Turning it on

1. **Consent first, release second** (one unconsented scope
   refuses the sign-in of everybody on the endpoint). In the tenant's
   registration → API permissions → add delegated `Sites.Read.All` → grant
   admin consent. Confirm by redeeming a refresh token and reading `scp`, with
   one scope you know is unconsented as the control.
2. Set `M365_MCP_SHAREPOINT=read` (values: `read` or `off`; anything else,
   `write` included, refuses to boot). `/health` then reports
   `"sharepoint": true`.
3. Reconnect the client. Tools are negotiated at connect time, so a session
   that connected before the rollout does not have them.

On the shared delegate endpoint the switch applies to everybody on it: The delegate
gets the tools too, and they read **with her own access** (her OneDrive, what
is shared with her), never the principal's OneDrive. That is tested.

## What a result carries

Every result carries `tenantId`. Names, paths, descriptions, people's display
names and file text are outsider-written and come back wrapped
`<email:… trust="external">`.

Every item carries what provenance Graph supplies: `id`, `driveId`, `siteId`,
`parentId`, `parentPath` (not on delta), `kind`, `size`, `mimeType`, `hashes`
(`quickXorHash`, `sha1Hash`, `sha256Hash` when present), `eTag`, `cTag`,
`createdAt`/`lastModifiedAt` (**when the item came to exist in this drive**,
which a migration resets), `fileSystemCreatedAt`/`fileSystemModifiedAt` (what
the uploading client reported, which usually survives a migration),
`createdBy`, `lastModifiedBy`, `webUrl`.

### Document text

`sharepoint_read_file` returns a document's words, not its bytes, for Word
(`.docx` and kin: body, footnotes, endnotes), Excel (each sheet in workbook
order, one row per line, cells tab-separated, values as stored, so a date is
its serial number), PowerPoint (slides in presentation order, then speaker
notes), OpenDocument (`content.xml`) and PDF (the text layer: a scan without
OCR has none, and the result says so). `as_base64: true` returns the bytes
instead. A document whose text cannot be extracted comes back as bytes with
`extractionError`. Bytes up to 256 KiB are `contentBase64`; a larger file comes in
parts of at most 512 KiB, each an embedded resource, as in `download_attachment`:
call again with `part` set to `nextPart` until it is null. Legacy binary `.doc`/`.xls`/`.ppt` are not parsed.

**Parsing never runs in the server process.** The release profile is
`panic = "abort"` and document parsers panic on malformed files (a PDF page
without a `MediaBox` does it to the PDF parser used here), so the server starts
its own binary as `m365-mcp extract-text <format>` with an empty environment,
the file on stdin, a 30-second deadline and at most 208 MiB of memory (416 MiB for files over 1 MiB, which are read one at a time). A panic, hang or zip bomb is that
one file's failure. `tests/extract_child.rs` drives the real child.

For reading a drive's documents rather than taking an inventory,
`sharepoint_drive_delta` with `readable_only: true` lists only present files
within the ceiling that `sharepoint_read_file` returns as text; the rest are
counted in `scanned_count` and the coverage says the page is not an inventory.

### Continuations

Every `next_link` is a short `nl_…` handle:
Graph's link stays on the server and is sent back to Graph byte for byte. A
handle is bound to the tool, its ids and the signed-in `tenant/subject`, lasts
an hour, and a Graph link passed in its place is refused before Graph is asked.

`sharepoint_drive_delta` also returns a `delta_link` handle on the last page of
an enumeration, from a separate store: **seven days**, at most 1024 live,
**forgotten on a restart** (which every deploy is). The recovery is always
available and the refusal says it: pass `since` set to the `resumeSince` the
enumeration returned (Graph's documented time token, OneDrive for Business and
SharePoint only), or take a new baseline.

## Building an inventory

1. **Discover.** `sharepoint_get_my_onedrive`; `sharepoint_search_sites` with
   a few terms; `sharepoint_list_followed_sites`; `sharepoint_get_site` for
   every site anybody remembers by address, because search misses sites;
   `sharepoint_list_subsites` down from each site, and `sharepoint_list_drives`
   for each site and subsite. Keep every drive id.
2. **Baseline each drive.** `sharepoint_drive_delta` with no handle, then
   `next_link` until `complete: true`. **Only a completed baseline is an
   inventory.** Microsoft states delta is the only enumeration guaranteed not
   to miss items written during the walk; folder paging can. Keep the
   `delta_link` and `resumeSince` it ends with.
3. **Incremental.** Later, `delta_link`, or `since=resumeSince` if the handle
   is gone. `change: deleted` means removed **from this drive**, which
   includes a move to another drive, where the same file reappears under a new
   id. A 410 says the token is too old: take a new baseline and diff it
   against the held inventory.
4. **Reconcile.** `sharepoint_reconcile` with the files expected (name, and
   path, size, date and `quickXorHash` where known) against up to three drives
   at a time. `same-content` (equal hash) and `same-path` say the file was
   found; `name-and-size` and `name-only` are leads. A drive that refused, or
   a search with a page the tool did not read, makes the verdict `incomplete`,
   never `not-found`.
5. **Read** what is needed with `sharepoint_read_file`, and versions with
   `sharepoint_list_versions`.

## What it cannot prove about history

**Delta is not historical proof and no tool here says otherwise.** Graph shows
the current state of drives the signed-in user can open now. Each of these is
invisible, and nothing on the Graph side says which:

- a file deleted before the first baseline, or emptied from the recycle bin;
- a drive belonging to an account that no longer exists or was never this
  user's (a predecessor OneDrive, another person's drive not shared);
- anything in another tenant or another mail system;
- a site never shared with this user;
- a version removed by retention or version limits;
- a file migrated into another drive, which has a **new id** there: reconcile
  it by `quickXorHash`, then path, name, size and date, and keep the
  uncertainty the verdict states.

`createdAt` on a migrated file is the migration date. The file-system dates are
the better evidence of age and are still only what the uploading tool reported.

Not covered by any tool here: list item attachments, OneNote section content
(a notebook is a `package` and is refused for reading), earlier versions'
content, files shared with the user from other drives as a listing (Microsoft
is retiring `sharedWithMe`; they are found through the owner's site or by
search), and meeting recordings.

## What isolates the user

| Property | Mechanism | Test |
|---|---|---|
| Tools only inside the grant | the router gains the tools only with the switch, which also adds the scope | `the_tools_exist_only_when_sharepoint_is_on_and_are_all_read_only`, `a_sharepoint_mount_challenges_advertises_and_reports_the_one_added_scope`, `the_factory_gives_every_session_the_sharepoint_tools_only_when_switched_on` |
| A continuation cannot cross users, drives, tools or kinds | handles bound to tool, ids and `tenant/subject`; delta links in their own store under their own tool name | `delta_handles_are_bound_to_their_drive_and_kind_and_since_survives_without_one`, `a_folder_pages_with_a_short_handle_graph_never_sees` |
| A continuation cannot leave the drive | `delta_continuation` accepts only this drive's delta function | `every_documented_delta_spelling_is_accepted_for_this_drive_only` |
| No pre-authenticated URL leaks | never emitted (projection is a whitelist); fetched without the bearer, `*.sharepoint.com` over https only, no redirects | the `read_file` tests and `a_baseline_enumerates_the_drive_then_the_delta_link_reads_the_changes` |
| Failure is never empty | 403/404/410 worded; malformed page, missing delta link, refused continuation, throttling and 3xx are errors or `complete: false` | `denied_and_invisible_are_explained_rather_than_reported_as_empty`, `throttling_and_redirects_fail_visibly_and_are_never_empty`, `a_delta_page_with_no_way_on_is_an_error_not_the_end` |
| A delegate keeps their own access | SharePoint calls are never rebased to `/users/{principal}` | `on_a_delegate_deployment_sharepoint_reads_with_the_actors_own_access` |

## Read from documentation, not measured here

Each of these is a claim from Microsoft's pages, pinned by fixtures, and has
never been checked against a live drive. Each fails loudly rather than silently if wrong:

- the delta continuation spellings (`?token=`, `(token='…')`, `?(token='…')`);
  an unknown spelling is refused with `complete: false`;
- the search continuation path (`search(q='…')` or `search(query='…')`, with
  `?$skiptoken`); Microsoft's example puts `&skipToken` in the path, which is
  refused the same way;
- `?token=<timestamp>` on OneDrive for Business;
- that the item GET without `$select` carries `@microsoft.graph.downloadUrl`;
- which status the download host uses for an expired link.

Graph's live `/me/chats` continuation differs from the documented one, so check
a shape above against a real response before you rely on it.
