# Security overview

This is the short version of how the proxy and Connector for M365 limit access and what they leave to others. The [threat model](threat-model.md) documents the threats, the controls, the available test evidence, the gaps and the remaining risks.

If you use the proxy for your own API, the first table below and [your security duties](../proxy/security.md) are for you. The second table and the parts about Microsoft Graph describe the connector only.

- [Report a vulnerability](reporting.md)
- [Who is responsible for what](threat-model.md#3-assumptions-and-responsibilities)
- [Where the design departs from published guidance](threat-model.md#departures-from-published-guidance)

A published [security advisory](https://github.com/novotnyllc/m365mcp/security/advisories/GHSA-7hr2-26gg-fjff) describes problems fixed in December 2026. Run `main` at or after commit `5c8ccaf8`.

No independent human security audit or penetration test has been done.

## What both parts trust

- **Microsoft Entra ID** for identity, tenant membership and consent.
- **Cloudflare** for the Worker runtime, storage and the Worker's OIDC identity.
- **The operator** for the build, secrets and policy.

The MCP client, its model, other users and all content returned by Microsoft Graph or your API are untrusted.

## What the proxy enforces

This applies to every server built on it, including the connector.

| Control | Behavior |
| --- | --- |
| Clients | Any client with valid published metadata or its own registration. S256 PKCE and a return address the client declared. Metadata reads are HTTPS only, follow no redirects and have size, time and concurrency limits |
| Identity | Signed ID token checks, enrolled tenant, invited member. Guests are refused. Removing someone ends their connections once the [new policy is active](../proxy/operate.md#confirm-that-a-change-is-active) |
| Access levels | One Entra application for each level. Each time Entra issues tokens for a connection, the workload scopes it reports for the delegated grant must equal the level's. Identity scopes are left out |
| Unfinished sign-ins | Limited in total and for each source address, together with lookups of client metadata. The proxy reference has [the numbers and how sources are counted](../proxy/reference.md#lifetimes-and-limits). Many sources together can still fill the totals, and [one invited member can hold every sign-in slot](threat-model.md#p-25). The operator's control for that is [an edge rate limit](../proxy/operate.md#limit-sign-ins-at-the-edge), which is a recommendation this project does not configure |
| Isolation | Each credential maps to one connection and one account |
| Tokens | Microsoft tokens stay in encrypted storage and reach the request handler only while it sends a call. MCP credentials are stored as digests, and the encrypted connection record lists the ones that work |
| Lifetimes | Codes last up to 60 seconds, access tokens up to 15 minutes and connections up to 90 days. Refresh tokens change at each use. See [all limits](../proxy/reference.md#lifetimes-and-limits) |
| Worker identity | Federated credential pinned to one Cloudflare account and one Worker. No stored client secret |
| Download links | Links issued by the proxy are random, single use and valid for at most 5 minutes. Stored as a digest with an encrypted request. They end with the access token, connection or invitation that created them. Files are sent as generic downloads and are never rendered |

## What the connector adds

| Control | Behavior |
| --- | --- |
| User choices | Every request, batch part and download is checked against what the user turned on. Addresses the connector does not recognize are refused unless everything is on |
| Subscriptions | The connector refuses requests it recognizes as creating, changing or deleting a Graph subscription. This applies at every level, also in a batch or inside the JSON body of another change. The rule compares names and has [known limits](threat-model.md#c-07) |
| Requests | No account selector and no tool that returns a Microsoft token. Graph host only, versioned paths, an allowlist of headers, size and time limits, no retries, redirect targets withheld |

## What it does not do

These follow from the design. Plan for them. The points about consent, content and records apply to any server on the proxy.

- **No confirmation of writes.** A request to send, change or delete runs at once if the user turned it on. The MCP client is the only place a user is asked.
- **No Microsoft enforcement of single choices.** Microsoft enforces the level, and even its read scopes [allow some changes](threat-model.md#two-limits-of-different-strength). The connector enforces the choices within it by reading the request, so a mistake there could allow something the level permits. A choice also covers everything its permissions allow. Editing files includes deleting them, and `.All` permissions span the organization.
- **No control over the client's other tools.** A model misled by something it reads can pass that content on through its own web access or another connector. Leaving editing and sending off does not prevent leaks.
- **No filtering of content.** Graph responses go to the client and its model as returned. Mail, documents and chat messages can carry instructions aimed at the model. A model that follows them can use everything the user turned on.
- **No sign-in on a download link.** Anyone who gets an unused link can download that one response. A misled model could pass it on.
- **No record of requests.** The connector stores no history of Graph requests. It keeps a short timeline of sign-in steps without client or account details. Use Microsoft 365 audit logs and [Microsoft Graph activity logs](https://learn.microsoft.com/en-us/graph/microsoft-graph-activity-logs-overview), which a tenant administrator has to turn on.
- **No proof of who started a sign-in.** Client identifiers are public names. Anyone can register a client under any name. A user who approves a sign-in they did not start gives that client what they turned on. The page tells people to continue only if they started the sign-in. The client's name and return address are under Technical details.

## Recommendations

These are for the connector. A developer using the proxy has [a list of their own](../proxy/security.md).

- Review application consent and user consent settings in Entra before inviting anyone. All M365 choices are visible, including immediate writes.
- Invite named members. Keep the list short.
- Use a client that confirms writes with the user and shows the exact request.
- Prefer one connection for each purpose, with only what it needs turned on.
- Keep [JavaScript reads](../reference/programs.md) off unless qualified.
- Test the deployed Worker for refusal of guests, uninvited members, foreign tenants, a changed redirect and a reused code before opening access.

## Remaining exposure

A stolen MCP bearer works until it expires or the connection is cut off. Trusted code and anyone who can deploy the Worker can read plaintext tokens in memory. Anyone who can write to the Durable Object's storage can end connections and [put back earlier copies of records](threat-model.md#p-20) without a key. A copy from before the upgrade that sealed the list of tokens can give them access to that connection for up to 30 days, or until the key that sealed it is removed. The Worker holds tokens for all three levels, so a compromised Worker exposes them all. A policy mistake can offer a higher level than intended. Local tests cannot show that the deployed platform enforces isolation, federation or limits.
