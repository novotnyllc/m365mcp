# Security

Report vulnerabilities as described in [SECURITY.md](../SECURITY.md).

## What the connector trusts

- **Microsoft Entra ID** for identity, tenant membership and consent.
- **Cloudflare** for the Worker runtime, storage and the Worker's OIDC identity.
- **The operator** for the build, secrets and policy.

The MCP client, its model, other users and all content returned by Graph are untrusted.

## What it enforces

| Control | Behavior |
| --- | --- |
| Clients | Any client with valid published metadata or its own registration. S256 PKCE and a return address the client declared. Metadata reads are HTTPS only, follow no redirects and have size, time and concurrency limits |
| Identity | Signed ID token checks, enrolled tenant, invited member. Guests are refused |
| Scopes | Selected scope names are requested explicitly. A token must contain every requested scope, and every Graph scope in it must be in the tenant's list |
| Isolation | Each credential maps to one connection and one account. Tools accept no account selector |
| Tokens | Microsoft tokens stay in encrypted storage and are never returned by a tool. MCP credentials are stored as digests |
| Lifetimes | 60-second codes, 15-minute access tokens, rotating refresh, 30 days idle and 90 days absolute. Connection check ends after 2 hours |
| Worker identity | Federated credential pinned to one Cloudflare account and one Worker. No stored client secret |
| Download links | Random, single use and valid for at most 5 minutes. Stored as a digest with an encrypted request. They end with the access token, connection or invitation that created them. Files are sent as generic downloads and are never rendered |
| Requests | Graph host only, versioned paths, an allowlist of headers, size and time limits, no retries, redirect targets withheld |

## What it does not do

These follow from the design. Plan for them.

- **No confirmation of writes.** With a write scope, a request to send, change or delete runs at once. The MCP client is the only place a user is asked.
- **No cap from the user's selection.** Microsoft can return [previously granted permissions](https://learn.microsoft.com/en-us/entra/architecture/authorize-applications-resources-workloads) beyond the scopes selected, including write and send scopes. The connection can use all of them. Only the tenant's configured list limits a connection.
- **No narrowing of scopes.** A scope allows everything Microsoft says it allows. `Files.ReadWrite` includes editing and deleting files, and `.All` scopes span the organization.
- **No filtering of content.** Graph responses go to the client and its model as returned. Mail, documents and chat messages can carry instructions aimed at the model. A model that follows them can use every scope the connection holds.
- **No sign-in on a download link.** Anyone who gets an unused link can download that one response. A misled model could pass it on.
- **No record of requests.** The connector stores no history of Graph requests. It keeps a short timeline of sign-in steps without client or account details. Use Microsoft 365 audit logs.
- **No proof of who started a sign-in.** Client identifiers are public names. Anyone can register a client under any name. A user who approves a sign-in they did not start gives that client the scopes Microsoft returns. Check the host beside the name.

## Recommendations

- Offer read scopes by default. Add write scopes for a tenant only when its administrator accepts immediate writes.
- Invite named members. Keep the list short.
- Use a client that confirms writes with the user and shows the exact request.
- Prefer one connection for each purpose, with the fewest scopes.
- Keep [JavaScript reads](programs.md) off unless qualified.
- Test the deployed Worker for refusal of guests, uninvited members, foreign tenants, a changed redirect and a reused code before opening access.

## Remaining exposure

A stolen MCP bearer works until it expires or the connection is cut off. Trusted code and anyone who can deploy the Worker can read plaintext tokens in memory. A policy mistake can offer more scopes than intended. Local tests cannot show that the deployed platform enforces isolation, federation or limits.
