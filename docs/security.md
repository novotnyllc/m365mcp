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
| Access levels | One Entra application for each level. A token must hold exactly the level's permissions at sign-in and at every renewal |
| Unfinished sign-ins | At most 192 before Microsoft identifies the person, and 16 from one source. A source is one IPv4 address or one IPv6 /48 network, so people behind one shared address share the 16. Client metadata reads have a total of 16 at a time, and 2 from one source. The address comes from Cloudflare's `CF-Connecting-IP` header. Without that header only the totals apply, so keep the "Remove visitor IP headers" transform off. The broker stores only a keyed digest of the address or network prefix. The unfinished sign-in expires after ten minutes, and cleanup removes expired rows. Changing the active storage key restarts the count for each source once. Many sources together can still fill either total. The operator's control for that is an edge rate limit on `/authorize`, which is a recommendation this project does not configure |
| User choices | Every request, batch part and download is checked against what the user turned on. Addresses the connector does not recognize are refused unless everything is on |
| Subscriptions | Creating, changing and deleting Graph subscriptions is refused at every level, also in a batch |
| Isolation | Each credential maps to one connection and one account. Tools accept no account selector |
| Tokens | Microsoft tokens stay in encrypted storage and are never returned by a tool. MCP credentials are stored as digests |
| Lifetimes | 60-second codes, 15-minute access tokens, rotating refresh, 30 days idle and 90 days absolute. Connection check ends after 2 hours |
| Worker identity | Federated credential pinned to one Cloudflare account and one Worker. No stored client secret |
| Download links | Random, single use and valid for at most 5 minutes. Stored as a digest with an encrypted request. They end with the access token, connection or invitation that created them. Files are sent as generic downloads and are never rendered |
| Requests | Graph host only, versioned paths, an allowlist of headers, size and time limits, no retries, redirect targets withheld |

## What it does not do

These follow from the design. Plan for them.

- **No confirmation of writes.** A request to send, change or delete runs at once if the user turned it on. The MCP client is the only place a user is asked.
- **No Microsoft enforcement of single choices.** Microsoft enforces the level. The connector enforces the choices within it by reading the request, so a mistake there could allow something the level permits. A choice also covers everything its permissions allow. Editing files includes deleting them, and `.All` permissions span the organization.
- **No control over the client's other tools.** A model misled by something it reads can pass that content on through its own web access or another connector. Leaving editing and sending off does not prevent leaks.
- **No filtering of content.** Graph responses go to the client and its model as returned. Mail, documents and chat messages can carry instructions aimed at the model. A model that follows them can use everything the user turned on.
- **No sign-in on a download link.** Anyone who gets an unused link can download that one response. A misled model could pass it on.
- **No record of requests.** The connector stores no history of Graph requests. It keeps a short timeline of sign-in steps without client or account details. Use Microsoft 365 audit logs.
- **No proof of who started a sign-in.** Client identifiers are public names. Anyone can register a client under any name. A user who approves a sign-in they did not start gives that client what they turned on. The page tells people to continue only if they started the sign-in. The client's name and return address are under Technical details.

## Recommendations

- Offer Read-only to a tenant first. Add levels only when its administrator accepts immediate writes.
- Invite named members. Keep the list short.
- Use a client that confirms writes with the user and shows the exact request.
- Prefer one connection for each purpose, with only what it needs turned on.
- Keep [JavaScript reads](programs.md) off unless qualified.
- Test the deployed Worker for refusal of guests, uninvited members, foreign tenants, a changed redirect and a reused code before opening access.

## Remaining exposure

A stolen MCP bearer works until it expires or the connection is cut off. Trusted code and anyone who can deploy the Worker can read plaintext tokens in memory. The Worker holds tokens for all three levels, so a compromised Worker exposes them all. A policy mistake can offer a higher level than intended. Local tests cannot show that the deployed platform enforces isolation, federation or limits.
