# Options and addresses

The types are in [grants.ts](https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/grants.ts) and [state.ts](https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/state.ts), and `Broker` is in [oauth.ts](https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/oauth.ts). The interface can change without notice.

## Options

Create the proxy with `new Broker(storage, env, options)` inside a Durable Object with SQLite storage.

| Option | Purpose |
| --- | --- |
| `name` | The name on the sign-in page |
| `audience` | The Application ID URI of the API, such as `api://<api-client-id>` |
| `levels` | A list of `{id, clientId, scopes}`, least access first. Each has its own Entra application. The first one also identifies people, and every tenant must allow all of its scopes |
| `renderChoices(levels, context)` | Returns the HTML for the choices, as inputs named `choice`. The levels are those the person may use |
| `resolve(chosen)` | Turns the submitted values into `{level, selected}`, or returns nothing to refuse them. The page appears again when nothing was chosen |
| `invitationOnly` | Optional. Set to true to offer all configured levels to every invited member. This ignores legacy tenant scope lists. The default requires and enforces those lists |
| `handle(request, grant, report)` | Your MCP handler. Returns the response for the client. Call `report` with a fixed reason to classify a refused request |
| `download(target, grant, signal)` | Optional. Returns a stream for a link made with `grant.link` |
| `subtitle` | Optional. A line under the name, as text or a function of the language |
| `choiceAssets` | Optional. `{css, js}` for the choices. They run under a one-time value in the page's content security policy |
| `signals` | Optional. A `Signals` object, if your handler counts failures too |

The context of `renderChoices` has these fields.

| Field | Meaning |
| --- | --- |
| `language` | The browser's `Accept-Language` header. The proxy's own text is in English, Spanish or Japanese |
| `details` | Escaped HTML with the client's name, the host of its metadata, its return address, and the person's tenant and object ID |
| `empty` | True after a form with nothing chosen |
| `check` | True for the built-in Connection check client |

## The grant

Your handler receives a grant for one connection.

| Member | Meaning |
| --- | --- |
| `level` | The `id` of the level |
| `selected` | What `resolve` returned. It can be undefined for a connection stored by an earlier version, which approved its whole level |
| `scopes` | The workload scopes that Entra reported for the delegated grant, by short name. They equal the level's list |
| `identity` | `tid`, `oid`, `name` and, when available, `email` and `nickname`, which is the tenant label from the policy. Use `tid` with `oid` to identify a person. The others are for display |
| `profileId` | A random identifier for this person in this installation. It changes if the person is removed and invited again |
| `clientId` | The client's identifier. It is a public name and proves nothing |
| `lineage`, `generation` | Internal bookkeeping that ties tokens to the connection. A handler does not need them |
| `dispatch(prepare)` | Calls `prepare(token)`, which returns a function that sends the request. Returns its result after checking the connection again |
| `recheck()` | Throws if the connection has ended |
| `link(target)` | Makes a single-use address for a download, or returns nothing when the person has 64 unused ones |

If the handler throws, the client normally gets status 503 with `temporarily_unavailable`. A refusal by the proxy itself, for example from `recheck`, gives 400, or 401 when the connection has ended. Return your own MCP errors for expected failures.

## Requests to the handler

Only the headers `Content-Type`, `Accept`, `Origin`, `MCP-Protocol-Version`, `MCP-Method` and `MCP-Name` reach the handler. A request with any other header that starts with `Mcp-`, such as a session identifier, is refused with status 400. The handler has no session, so each request stands alone.

## Environment

| Name | Value |
| --- | --- |
| `ISSUER` | The HTTPS origin of the server |
| `ENTRA_CLIENT_ID` | An application ID that stored records are bound to. Use the client ID of any one level, choose it once and never change it |
| `ENTRA_OIDC` | The binding that issues the Worker's identity token |
| `ENTRA_OIDC_ISSUER`, `ENTRA_OIDC_SUBJECT` | The identity that Entra trusts. Required as soon as anyone is invited |
| `BROKER_KEYS` | `{"active": "<id>", "keys": {"<id>": "<32 random bytes, base64url>"}}` |
| `BROKER_POLICY` | JSON with the invited people. See [the format](operate.md#invite-people) |

The proxy checks the form of these when it starts and [refuses to run](troubleshooting.md#every-address-fails) if it is wrong. A value that is well formed and incorrect, such as another Worker's subject, shows up later as a failed sign-in.

## Addresses

| Address | Purpose |
| --- | --- |
| `/mcp`, `/mcp/v2`, `/mcp/org` | The MCP server. The three reach the same handler, which can tell them apart by path |
| `/.well-known/oauth-protected-resource` | [Resource metadata](https://www.rfc-editor.org/rfc/rfc9728.html), also with each MCP path appended |
| `/.well-known/oauth-authorization-server` | [Server metadata](https://www.rfc-editor.org/rfc/rfc8414.html) |
| `/register` | [Dynamic registration](https://www.rfc-editor.org/rfc/rfc7591.html) |
| `/authorize`, `/oauth/callback`, `/oauth/consent` | The sign-in in the browser |
| `/token`, `/revoke` | Token exchange, renewal and [revocation](https://www.rfc-editor.org/rfc/rfc7009.html) |
| `/download/...` | Single-use downloads |
| `/clients/connection-check.json` | Metadata of the built-in [Connection check](operate.md#connection-check) client |

## Lifetimes and limits

| Item | Limit |
| --- | --- |
| Sign-in, from start to finish | Up to 10 minutes |
| Authorization code | Up to 60 seconds. Less if the sign-in or the Microsoft token ends sooner |
| Access token | Up to 15 minutes. Less if the Microsoft token or the connection ends sooner |
| Earlier access tokens that keep working after a renewal or after the upgrade that [sealed the list of tokens](../security/threat-model.md#p-20) | The latest 64, each until its own expiry |
| Connection | Up to 30 days without use and 90 days in total |
| Connection check | Up to 2 hours from the code exchange |
| Unused download link | Up to 5 minutes. Less if the access token or connection ends sooner |
| Unused download links for each person | 64 |
| Sign-ins waiting for Microsoft to identify the person | 192 in total and 16 from one source |
| All unfinished sign-ins and unused codes together | 256. The 64 above the 192 are left for people already identified |
| Metadata lookups at the same moment | 16 in total and 2 from one source |

All of these are constants in the code, and this table is their one full list in the guides.

A source is one IPv4 address or one IPv6 /48 network, taken from Cloudflare's `CF-Connecting-IP` header. People behind one shared address share its limit. Without the header only the totals apply. The proxy stores a keyed digest of the address or prefix, and changing the active storage key restarts the count once. There is [no separate limit for one identified person](../security/threat-model.md#p-25).
