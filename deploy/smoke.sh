#!/usr/bin/env bash
# Live smoke test for m365-mcp. Runs real requests against the public host
# through the edge, never localhost.
#
#   HOST=m365-mcp.example.com ./deploy/smoke.sh               # resolve normally
#   HOST=m365-mcp.example.com EDGE_IP=192.0.2.10 ./deploy/smoke.sh  # pin the edge address
#
# Exits non-zero on the first failure so it can gate a promote. Deliberately
# does NOT exercise the OAuth rate limiter: tripping a global bucket on a live
# host would deny sign-ins to real users for as long as it takes to refill.
set -uo pipefail

HOST="${HOST:?set HOST to the public host name}"
EDGE_IP="${EDGE_IP:-}"
BASE="https://${HOST}"
CURL=(curl -sS --max-time 20)
if [ -n "$EDGE_IP" ]; then CURL+=(--resolve "${HOST}:443:${EDGE_IP}"); fi

pass=0 fail=0
ok()   { printf '  \033[32mok\033[0m   %s\n' "$1"; pass=$((pass + 1)); }
bad()  { printf '  \033[31mFAIL\033[0m %s\n     %s\n' "$1" "$2"; fail=$((fail + 1)); }
check() { # check <name> <expected> <actual>
  if [ "$2" = "$3" ]; then ok "$1"; else bad "$1" "expected [$2], got [$3]"; fi
}
contains() { # contains <name> <needle> <haystack>
  case "$3" in *"$2"*) ok "$1";; *) bad "$1" "missing [$2] in: ${3:0:200}";; esac
}
absent() { # absent <name> <needle> <haystack>
  case "$3" in *"$2"*) bad "$1" "unexpected [$2] in: ${3:0:200}";; *) ok "$1";; esac
}

echo "smoking ${BASE} via ${EDGE_IP}"

echo "health"
health=$("${CURL[@]}" "${BASE}/health")
contains "reports ok"                '"ok":true'                              "$health"
contains "Entra is configured"       '"entraConfigured":true'                 "$health"
contains "resource is the /mcp URL"  "\"resource\":\"${BASE}/mcp\""           "$health"

echo "discovery"
prm=$("${CURL[@]}" "${BASE}/.well-known/oauth-protected-resource/mcp")
contains "RFC 9728 resource is exact" "\"resource\":\"${BASE}/mcp\""          "$prm"
for path in .well-known/oauth-authorization-server .well-known/openid-configuration; do
  doc=$("${CURL[@]}" "${BASE}/${path}")
  contains "${path} advertises jwks_uri"      '"jwks_uri"'                    "$doc"
  contains "${path} is PKCE-only"             '"code_challenge_methods_supported":["S256"]' "$doc"
  contains "${path} takes no client secret"   '"token_endpoint_auth_methods_supported":["none"]' "$doc"
done

echo "unauthenticated /mcp"
challenge=$("${CURL[@]}" -o /dev/null -D- "${BASE}/mcp" | tr -d '\r')
contains "401 challenge"                'HTTP/2 401'                          "$challenge"
contains "points at its own metadata"   "resource_metadata=\"${BASE}/.well-known/oauth-protected-resource/mcp\"" "$challenge"

echo "dynamic client registration"
dcr=$("${CURL[@]}" -X POST "${BASE}/register" -H 'Content-Type: application/json' \
  -d '{"client_name":"smoke","redirect_uris":["grokbot://mcp/oauth/callback","cursor://anysphere.cursor-mcp/oauth/callback","http://localhost:8787/callback","https://claude.ai/api/mcp/auth_callback"]}')
contains "accepts the native client callbacks" '"grokbot://mcp/oauth/callback"' "$dcr"
contains "hands back a public client"          '"token_endpoint_auth_method":"none"' "$dcr"
absent   "never claims a client secret"        'client_secret'                 "$dcr"

rejected=$("${CURL[@]}" -o /dev/null -w '%{http_code}' -X POST "${BASE}/register" \
  -H 'Content-Type: application/json' -d '{"redirect_uris":["https://attacker.example/cb"]}')
check "refuses an unlisted redirect_uri" "400" "$rejected"

echo "authorization proxy"
verifier=$(head -c 32 /dev/urandom | base64 | tr -d '=+/' | cut -c1-43)
challenge_b64=$(printf '%s' "$verifier" | openssl dgst -binary -sha256 | base64 | tr '+/' '-_' | tr -d '=')
authz="${BASE}/authorize?response_type=code&client_id=smoke&redirect_uri=grokbot%3A%2F%2Fmcp%2Foauth%2Fcallback&state=s1&code_challenge=${challenge_b64}&code_challenge_method=S256&resource=${BASE}/mcp"
location=$("${CURL[@]}" -o /dev/null -w '%{redirect_url}' "$authz")
contains "redirects to Entra"                  'login.microsoftonline.com'     "$location"
contains "sends only our own callback"         "redirect_uri=https%3A%2F%2F${HOST}%2Foauth%2Fcallback" "$location"
contains "forwards the PKCE challenge"         'code_challenge_method=S256'    "$location"
absent   "never leaks the client scheme to Entra" 'grokbot'                    "$location"

no_pkce=$("${CURL[@]}" -o /dev/null -w '%{http_code}' \
  "${BASE}/authorize?response_type=code&client_id=smoke&redirect_uri=grokbot%3A%2F%2Fmcp%2Foauth%2Fcallback&state=s1")
check "refuses a client without PKCE" "400" "$no_pkce"

foreign=$("${CURL[@]}" -o /dev/null -w '%{http_code}' \
  "${BASE}/authorize?response_type=code&client_id=smoke&redirect_uri=https%3A%2F%2Fattacker.example%2Fcb&state=s1&code_challenge=${challenge_b64}&code_challenge_method=S256")
check "refuses an unlisted redirect_uri" "400" "$foreign"

printf '\n%d passed, %d failed\n' "$pass" "$fail"
[ "$fail" -eq 0 ]
