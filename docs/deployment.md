# Deployment

A generic guide to running m365-mcp behind your own reverse proxy or
Kubernetes ingress. Host names are examples.

## Container

Distroless, non-root (UID 65532), listening on port 3000. Pin the image by
digest as well as tag: `ghcr.io/take-back-control/m365-mcp:<version>@sha256:...`.
To release, push a `vX.Y.Z` tag on `main`; the Release workflow scans and
publishes the image and creates the GitHub release. Nothing is published from a
branch or pull request build.

## Configuration

Set the variables in the README's Configuration table. At minimum:
`M365_MCP_RESOURCE_URL`, `M365_MCP_TENANT_ID` (the Directory GUID) and
`M365_MCP_CLIENT_ID`. Keep them in your secret store or configuration; the
tenant id is not a secret (see below), but it belongs to the deployment.

**Draft ledger volume.** To keep draft records across restarts, mount a small
writable volume (for example `ReadWriteOnce`, 1 GiB), set
`M365_MCP_STATE_DIR` to its path, make it writable for UID 65532 (`fsGroup:
65532`), and use a `Recreate` rollout because a `ReadWriteOnce` volume cannot
attach to the old and the new pod at once. Without it the server keeps draft
records in memory and says so in its log.

## Ingress requirements

- Forward to container port **3000**.
- Do **not** buffer responses. `/mcp` returns SSE; a buffering proxy breaks
  streaming tool calls.
- Proxy read/idle timeout of at least 120 s so streamable HTTP responses are
  not cut off.
- Preserve the `Host` header: the app validates it and answers 403 to a
  rewritten one.
- Do not strip `WWW-Authenticate` from 401 responses; that header is how MCP
  clients discover the authorization server.

## Probes

`GET /health`, no auth, 200 JSON, for readiness and liveness.

A `403 session belongs to another user` on `/mcp` is the session-to-subject
binding doing its job: each session id is pinned to the `sub` that created it.
A session id the process has no binding for is passed through to the
transport rather than rejected, so a binding that has aged out does not become
a 403 for the session's rightful owner.

`entraConfigured: false` in `/health` means `M365_MCP_CLIENT_ID` is unset: the
process is up and metadata serves, but `/authorize` returns 503 and
`/register` returns 404. That is deliberate, so a missing client id cannot
crash-loop the deployment.

## Changing the requested scopes

The **authorize** leg names every scope the server requests, so a new sign-in
against a scope the tenant has not consented to fails at consent. **Consent
the scope on the app registration before releasing the code (or switching on
the family) that requests it.** The refresh form sends no `scope`, so
an unconsented addition does not refuse refreshes, but new sign-ins still fail.

## Token format

Entra issues **v1.0** tokens for Graph, so the `iss` this server receives is
`https://sts.windows.net/{tid}/` and not the
`https://login.microsoftonline.com/{tid}/v2.0` the tenant's discovery document
advertises. For Graph tokens only the tenant id in the issuer path is checked,
against the token's `tid` and the configured tenant.

## The tenant GUID is public

The Directory (tenant) ID appears in `/.well-known/oauth-authorization-server`
and `/.well-known/openid-configuration` (`issuer`, `jwks_uri`), in the
`/authorize` redirect (Entra's authorize endpoint is tenant-scoped) and in
`/health`. Three of the four are forced by the protocols, so do not treat it as
a secret.

## Verifying a release

Run the live smoke test against the real host, never localhost:

    HOST=m365-mcp.example.com ./deploy/smoke.sh

It checks health, both discovery documents, the 401 challenge, DCR, and the
authorization proxy's redirect rewriting and PKCE enforcement, and exits
non-zero on the first failure so it can gate a promote. Set `EDGE_IP` to pin
the address the host resolves to.
