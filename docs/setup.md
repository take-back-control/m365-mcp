# Setup: identity provider, Entra registration and OAuth

All host names below are examples: replace `m365-mcp.example.net` with your
own public host.

## Identity provider

Microsoft Entra, your own tenant. `common`, `organizations` and `consumers`
are rejected at boot.

No tenant GUID is committed anywhere in this repo. `M365_MCP_TENANT_ID` is
required and must be the Directory (tenant) ID; a domain is refused at boot.
It is not cosmetic: `auth.rs` only enforces strict `tid`
equality on inbound tokens when the configured tenant looks like a directory
id, so the GUID is the stricter of the two settings.

## Public URL

| | |
|---|---|
| MCP endpoint | `https://m365-mcp.example.net/mcp` |
| RFC 9728 `resource` | `https://m365-mcp.example.net/mcp` |
| Protected-resource metadata | `https://m365-mcp.example.net/.well-known/oauth-protected-resource/mcp` |
| Authorization-server metadata | `https://m365-mcp.example.net/.well-known/oauth-authorization-server` |
| Entra callback (the only one) | `https://m365-mcp.example.net/oauth/callback` |

The `resource` field is the `/mcp` **path**, not the origin, and the
`WWW-Authenticate` challenge on a 401 points at the path-inserted document.

## Adding it to a client

**Cursor / Grok Bot desktop** — add the MCP server URL
`https://m365-mcp.example.net/mcp`. The client 401s, reads the
protected-resource metadata, registers at `/register`, and opens a browser.

**claude.ai Custom Connector** — the same URL.

Custom-scheme callbacks are first-class and **compiled in**:

- `cursor://anysphere.cursor-mcp/oauth/callback`
- `grokbot://mcp/oauth/callback`
- `http://localhost:8787/callback`
- `https://www.cursor.com/agents/mcp/oauth/callback`
- `https://claude.ai/api/mcp/auth_callback`
- `https://claude.com/api/mcp/auth_callback`
- `https://chatgpt.com/connector_platform_oauth_redirect`

A rejected URI is logged as a fixed reason (`redirect_uri_not_allowlisted`),
never the URI itself, which is whatever an unauthenticated caller sent.

You do **not** need to put `cursor://` in `M365_MCP_OAUTH_REDIRECT_URIS`, and
if you do, the process still boots — `validate_redirect_uri` treats custom
schemes as first-class rather than assuming http(s).

Entra never sees any of those. The proxy holds the client's redirect URI, sends
Entra only `https://m365-mcp.example.net/oauth/callback`, then 303s the code
back to the client — including to `cursor://`.

Extra exact-match URIs are additive:

    M365_MCP_OAUTH_REDIRECT_URIS=https://some-other-client.example/callback

---

## Entra app registration — the exact clicks

Do this at https://entra.microsoft.com signed in as someone who can register
applications in your tenant.

### 1. Create the app

1. Top-left tenant switcher → confirm you are in your organisation, not a
   personal or other-org directory.
2. Left nav → **Identity** → **Applications** → **App registrations**.
3. Click **+ New registration**.
4. **Name:** `m365-mcp`
5. **Supported account types:** select **Accounts in this organizational
   directory only (Single tenant)**.
   If you will use `M365_MCP_GUEST_TENANTS`, choose **Accounts in any
   organizational directory** instead; the server still accepts only your home
   tenant's bearers. Do not pick a personal-accounts option.
6. **Redirect URI:** leave the dropdown alone and the box empty on this page.
7. Click **Register**.
8. On the **Overview** blade, copy **Application (client) ID** →
   this is `M365_MCP_CLIENT_ID`.
9. Copy **Directory (tenant) ID** → this is `M365_MCP_TENANT_ID`. It must
   be the GUID: the server refuses to start with a domain such as
   `example.net`, because the home-tenant check on every bearer compares it
   with the token's `tid`.

### 2. Redirect URI and public-client flows

10. Left nav of the app → **Authentication**.
11. Click **+ Add a platform** → choose **Mobile and desktop applications**.
12. Ignore the pre-ticked suggestions. In **Custom redirect URIs**, enter
    exactly:

        https://m365-mcp.example.net/oauth/callback

13. Click **Configure**.
14. Scroll to **Advanced settings** → **Allow public client flows** → set to
    **Yes**. Click **Save**.

**Do not add `cursor://`, `grokbot://`, `http://localhost:...`, or any
claude.ai URL to Entra.** The proxy owns every client-side redirect URI; Entra
only ever needs the one https callback above. Adding them there is what breaks
the flow, not what fixes it.

### 3. Graph permissions (delegated)

15. Left nav → **API permissions** → **+ Add a permission** → **Microsoft
    Graph** → **Delegated permissions**.
16. Tick, using the search box one at a time:
    - `User.Read`
    - `Mail.Read`
    - `Calendars.Read`
    - `Chat.Read`
    - `Team.ReadBasic.All`
    - `Channel.ReadBasic.All`
    - `ChannelMessage.Read.All` (needs admin consent; used by the channel
      message tools and `teams_digest`; not requested at sign-in, but Entra
      includes it in the token once consented)
17. Click **Add permissions**.
18. Click **Grant admin consent for \<your organisation>**, then **Yes**. The Status
    column should read *Granted* on every row.

Each opt-in family adds its own delegated permissions to every sign-in while
it is on; consent them here **before** anyone signs in with the family on. One unconsented
scope refuses every sign-in on the endpoint. The exact names for the current
switches are in `scopes_supported` at `/.well-known/oauth-protected-resource/mcp`;
leave out `openid` and `offline_access`.

`openid` and `offline_access` are OpenID Connect scopes requested on the
authorize call — the server adds them itself. Do **not** add them under Graph
API permissions.

If you cannot grant admin consent, leave the server running: `/authorize` still
reaches Entra and stops on the admin-approval page. That is an Entra click
outstanding, not a code gap.

### 4. Paste the client ID

    M365_MCP_RESOURCE_URL=https://m365-mcp.example.net
    M365_MCP_CLIENT_ID=<Application (client) ID from step 8>
    M365_MCP_TENANT_ID=<Directory (tenant) ID from Entra Overview>

Keep both ids in your secret store or configuration; neither is a secret,
but they belong to the deployment rather than to the code.

Restart the process. `/register` (DCR) returns 404 until `M365_MCP_CLIENT_ID`
is set — the DCR shim hands out that client ID, so it has nothing to hand out
before then. Everything else (health, both metadata documents, the 401
challenge) works without it.

Do not add a client secret. This is a public PKCE client, which is what Cursor
and Grok Bot DCR expect. If you ever do want a confidential client, register
the same callback under **Web** instead, set `M365_MCP_CLIENT_SECRET`, and turn
public-client flows back off.

---

## Sessions, token validation, and throttling

The MCP transport is streamable HTTP with rmcp's in-process
`LocalSessionManager`. `initialize` creates a session id, idle sessions live
for about 30 minutes, and a 2048-session cap bounds memory. Each session id is
bound to the `sub` that created it: the transport would otherwise accept any
session id on any request carrying a valid token, letting a second
authenticated tenant member read from and write into another user's stream.
A presented id owned by someone else is 403; one with no binding is left to
the transport, so an aged-out binding never becomes a 403 for its rightful
owner. A client's first
`whoami` therefore follows the same initialized session instead of racing a
missing or already-expired session.

Sessions live in memory. A restart or a pod rollout drops them, and clients
re-`initialize` on the next request; the transport is not multi-replica safe
without a shared session store (rmcp exposes a `SessionStore` trait for that,
unused here) or sticky routing.

For each bearer, expiry, Graph audience, tenant, client id and the subject
allowlist are checked first. Graph `GET /me` then confirms the token, because
nobody but Graph can verify a Graph token's signature. The answer is cached for
60 seconds, so a revoked token can keep working that long, and a Graph outage
also blocks new requests.

- Graph 429/502/503/504 are retried with `Retry-After` honoured, up to three
  attempts; 403 and other permanent failures return immediately;
- a tool call that Graph throttles or fails is a tool error, not a 401;
- a bearer that fails a check or that Graph refuses gets the 401 discovery
  challenge, except an account that is not on the allowlist, which gets 403;
  when Graph does not answer the `/me` check, the answer is 503.

Only a token issued for this server's own API is verified locally, against the
tenant's JWKS. A JWKS refetch triggered by an unrecognised `kid` is floored at
one per 60 seconds, behind a mutex that also collapses a concurrent burst into a single
upstream call. Without it, anyone could make this process call Entra twice per
request — discovery then JWKS — by presenting a syntactically valid JWT with a
random `kid`, on an endpoint that sits outside the OAuth rate limiter. Key
rollover still converges; it is delayed by at most that minute. When Entra does
not answer, the held keys stay in use for up to two hours after the last fetch.

`/authorize`, `/register` and `/token` sit behind a token bucket (default burst
60, one token back per second, `M365_MCP_RATE_LIMIT_OAUTH_*`). It is global
rather than per-IP because behind a reverse proxy the peer address is always
the proxy, so per-IP would mean trusting a client-controlled `X-Forwarded-For`. `/oauth/callback` is never limited — it is
Entra completing a sign-in already in progress.

Tokens are never logged, and never written to disk. One INFO line per request
records method, path, status, user-agent and origin; no Authorization header,
query string or body is included, since bearers, authorization codes and
`code_verifier`s all pass through there.

## OAuth surface

- `WWW-Authenticate` on 401 carries `resource_metadata`, the required `scope`
  set, and `error="invalid_token"` when a credential was presented and rejected.
- PKCE is mandatory: `/authorize` refuses a request without `code_challenge`
  or with a method other than `S256`, and `/token` refuses an
  `authorization_code` grant without `code_verifier`.
- RFC 8707: a `resource` parameter is accepted at `/authorize` and `/token`
  when it names `https://m365-mcp.example.net/mcp` (or the bare origin), and
  rejected with `invalid_target` otherwise. Entra never sees it — it does not
  implement resource indicators.
- RFC 9207: the callback appends `iss` on success and on error, and the
  authorization-server metadata sets
  `authorization_response_iss_parameter_supported`.
- The transport validates the `Host` and `Origin` headers; a foreign `Origin`
  gets 403 rather than merely missing CORS headers.

### Known deviations from the current spec

- **Token audience.** Clients receive, and this server accepts, Microsoft
  Graph-audience tokens. The spec wants a token issued *for this resource*, with
  a separate upstream token obtained by the server. Closing it properly means
  issuing our own tokens and doing on-behalf-of exchange to Graph. Until then
  the `appid`/`azp` binding above is what stands between this server and any
  other app's Graph token in your tenant.
- **Consent interstitial.** A proxy with a static client id is supposed to
  collect its own consent per registered client before forwarding to the
  upstream authorization server. Here the exact-match redirect allowlist bounds
  the exposure instead; there is no interstitial.
- **Client ID Metadata Documents.** The 2026-07-28 revision prefers CIMD and
  marks DCR deprecated. `/register` is still a DCR shim, and the metadata does
  not advertise `client_id_metadata_document_supported`.
- **Protocol revision.** The server negotiates up to `2025-11-25`. The
  `2026-07-28` revision removes protocol sessions and the GET stream; it is
  switched off because the session cap and session ownership need sessions.

## Run locally

    cp .env.example .env
    set -a; source .env; set +a
    M365_MCP_BIND_ADDR=127.0.0.1:3000 cargo run
    curl -s http://127.0.0.1:3000/health

Without `M365_MCP_BIND_ADDR` the server listens on every interface
(`0.0.0.0:3000`). `.env` needs only `M365_MCP_TENANT_ID` here. A **full OAuth round-trip does not work
locally**, because Entra will only redirect to the public
`https://m365-mcp.example.net/oauth/callback`. Locally you can exercise health,
both metadata documents, DCR, and the 401 challenge; for a real sign-in, use
the deployed host (or a tunnel whose public URL you set as
`M365_MCP_RESOURCE_URL` *and* register in Entra).

Gate with the toolchain CI pins and the Dockerfile ships, not your default —
a bare `cargo clippy` on some other version proves nothing about CI:

    rustup run 1.93.0 cargo fmt --all --check
    RUSTFLAGS=-Dwarnings rustup run 1.93.0 cargo clippy --all-targets \
      --all-features --locked -- -D warnings
    RUSTFLAGS=-Dwarnings rustup run 1.93.0 cargo test --all-features --locked
