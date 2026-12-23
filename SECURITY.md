# Security

## Reporting

Please don't open a public issue. Report it privately through GitHub:
<https://github.com/take-back-control/m365-mcp/security/advisories/new>

Include what the issue is, a minimal reproduction, and the version or image
tag you tested. Reports are read and answered as time allows; this is a small
project without a fixed response time.

## Out of scope

- Anything that requires Microsoft Entra, Microsoft Graph or your secret store
  to be compromised already.
- Bugs in upstream dependencies (`rmcp`, `jsonwebtoken`, Microsoft services).
  Report those upstream, and tell us too if m365-mcp makes them worse.
- A malicious operator. This server sees what its users can see in Microsoft
  365; run your own.
