# Protect a remote MCP server with Entra ID

The standalone profile retains the configured backend’s interface behind direct, ACA or Cloudflare ingress. For Microsoft 365 use the [integrated deployment](deploying-m365mcp.md). The bundled Microsoft 365 permission policy requires its matching listener digest, controller configuration and Code Mode. Leave those settings out for a custom backend.

Use this sidecar when your backend accepts a delegated Entra bearer token on `POST /mcp`. The sidecar accepts one JSON-RPC 2.0 object per request, replaces the client token with the delegated token and streams the response except when filtering tool lists. A stdio server, a server requiring a separate GET stream or a backend expecting its own API key needs an adapter.

Only the proxy should have public ingress. Trust every configured origin with the user's delegated token. Restrict backend access to the proxy, validate token audience and permissions at the API, and keep request bodies, headers, cookies and query strings out of logs.

## Register the proxy and provision storage

1. Create a dedicated confidential Web application for accounts in any organizational directory. Use the public-cloud `organizations` authority. Register only the canonical HTTPS origin plus `/callback`. Disable public flows and implicit grants, remove SPA/native redirects, lock app instance properties and keep owners minimal. Add the delegated API scope you intend to request and arrange consent. Give the application no app permissions, app roles, directory roles or Azure roles. The repository's setup script provisions Microsoft Graph permissions specifically. Configure a custom API registration independently.
2. Set `optionalClaims.idToken` to include `{"name":"acct","essential":false}`. By default the proxy requires numeric `acct=0` even on refresh. Missing claims and guests fail closed. Leave `ALLOW_GUESTS=false` unless you accept guests **and** identities missing the claim.
3. Set `ENTRA_CLIENT_ID` to the Web application ID. Choose exactly one authentication method below.
4. Create an Azure Cosmos DB for NoSQL database and an `auth_state` container with hash partition key `/pk`, version 2, and `defaultTtl=-1` for item expiry. Disable local auth. Set `COSMOS_ENDPOINT` to the HTTPS account origin and `COSMOS_DATABASE` to the database name. Both the proxy and grant CLI accept [Azure's endpoint format](https://learn.microsoft.com/en-us/rest/api/cosmos-db-resource-provider/database-accounts/get?view=rest-cosmos-db-resource-provider-2024-11-15) with the explicit default port, such as `https://db.documents.azure.com:443/`. Use a dedicated database and keyring per deployment.
5. Grant the storage identity two Cosmos SQL data roles. At account root grant only `Microsoft.DocumentDB/databaseAccounts/readMetadata`. On `/dbs/<database>/colls/auth_state` grant item create, read, replace, upsert and delete, plus `executeQuery` and `readChangeFeed`. Copy the exact actions and scopes from [cosmos.bicep](../infra/modules/cosmos.bicep). ARM Contributor is unnecessary for the runtime.

| Host | Entra client authentication | Cosmos credential |
| --- | --- | --- |
| Azure | Attach a dedicated user-assigned managed identity (UAMI). Set `UAMI_CLIENT_ID` to its client ID. Add one federated identity credential on the Web app with issuer `https://login.microsoftonline.com/<home-tenant-guid>/v2.0`, subject equal to the UAMI **principal ID** and audience `api://AzureADTokenExchange`. | Same UAMI with the two SQL roles and no ARM permissions |
| Outside Azure | Inject a single active Web application secret as `ENTRA_CLIENT_SECRET`. Track expiry and rotate it in Entra and the secret store. | `DefaultAzureCredential` needs its own identity. For example, supply `AZURE_TENANT_ID`, `AZURE_CLIENT_ID` and `AZURE_CLIENT_SECRET` for a separate storage principal with the two SQL roles. |

## Set the access policy

Use comma-separated strings for lists. Omit unused optional variables instead of supplying empty values. See [config.ts](../sidecar/src/config.ts) for validation.

- `PUBLIC_BASE_URL` is the canonical HTTPS origin. Include its exact host in `ALLOWED_HOSTS`. Preserve Host through the TLS terminator and send it on probes. `TRUSTED_PROXY_MODE` defaults to `none` for direct connections and limits by socket address. Use `aca` only behind [Azure Container Apps HTTP ingress](https://learn.microsoft.com/en-us/azure/container-apps/ingress-overview). It validates the rightmost address in `X-Forwarded-For`, which ACA appends, and ignores earlier values. Use `cloudflare` only behind restricted Cloudflare ingress that supplies a trustworthy `CF-Connecting-IP`. Both proxy modes reject missing or invalid source addresses on application routes.
- Supply `ALLOWED_TENANTS`, `ALLOWED_SUBJECTS` or both. **They are additive.** `ALLOWED_TENANTS=example.org,partner.example` trusts every eligible member of both directories. For named users only, omit it and set `ALLOWED_SUBJECTS` to comma-separated `domain/oid` or `tid/oid` pairs.
- At startup, the proxy resolves each domain through Entra OIDC discovery and checks the issuer for a tenant GUID. The runtime checks the signed ID token's audience, issuer and immutable tenant and object IDs. Mutable email and UPN claims cannot grant access through an nOAuth-style email match. Domain ownership can change between starts. Pin tenant GUIDs to avoid following such changes.
- `MASTER_KEYS` is a secret JSON object mapping key IDs to base64-encoded random 32-byte keys. Set `ACTIVE_KID` when multiple keys exist. See [key custody and rotation](deploying-m365mcp.md#key-custody-and-rotation).
- `ABSOLUTE_GRANT_TTL_S` is an optional positive lifetime in seconds for new grants. Consider `2592000` for external organizations. Omission leaves a sliding 90-day refresh window subject to Entra policy.
- `MCP_BODY_LIMIT_BYTES` defaults to 10485760. Align ingress limits with this value. The proxy admits four concurrent MCP requests per grant before storage access. Each replica reserves up to 16 MiB of request bodies across grants, or one maximum-sized request if you raise the limit above 16 MiB. A chunked request reserves its full configured maximum until the body arrives. Exceeding concurrent capacity returns 429. An oversized body returns 413. Leave memory for parsing, serialization and runtime overhead.

### Scopes and presets

`ALLOWED_SCOPES` is mandatory. Use space- or comma-separated delegated scope names. By default each preset reads `scopes_supported` from its origin's `/.well-known/oauth-authorization-server` during startup. Discovery must return a nonempty subset of the allowlist. The client sees the union. To skip discovery, set `ENTRA_SCOPES` to a permitted list that applies to **every** preset. Use scopes for a single resource per request.

The proxy appends `openid profile offline_access` after the API scopes for incremental consent and renewal. Entra requires [the profile scope for the immutable object ID](https://learn.microsoft.com/en-us/entra/identity-platform/id-token-claims-reference). Keep those OpenID scopes separate from the API scope allowlist.

`PRESETS` is a JSON array of unique display names and origins. Use HTTPS or HTTP on literal loopback. With one backend, put restricted presets first and give each an explicit `tools` list. Without permission groups, the form starts with no preset selected. Choose one to approve, or cancel without selecting a preset. For example, an inventory service could offer these choices.

```json
[
  {"name":"Lookup","origin":"https://inventory.example.org","tools":["lookup"]},
  {"name":"Manage","origin":"https://inventory.example.org","tools":["lookup","reserve"]}
]
```

Without `PERMISSION_GROUPS`, a preset's optional `tools` list checks `tools/call` by exact name. Other methods, including `tools/list`, can still reach the backend. Enforce resource access, alternate methods and tool arguments there. For stronger separation, run distinct backends exposing only their intended operations. Revoke existing grants before repurposing a preset name.

### Optional permission groups

Set `PERMISSION_GROUPS` to a JSON object to let users combine areas on one grant. Keep `PRESETS` to define the two listeners. For example, use `Lookup` and `Manage` from the inventory example as the read and write routes. For these two presets on the same origin, set both `ALLOWED_SCOPES` and `ENTRA_SCOPES` to the two API scopes below. With separate origins and discovery, the proxy checks at startup that the read and write listeners advertise the exact scope sets needed by the complete read-only and full selections, respectively. Replace the example resource URI with the one registered for your API.

```json
{
  "readPreset": "Lookup",
  "writePreset": "Manage",
  "groups": [
    {
      "id": "stock",
      "section": "Warehouse",
      "label": "Inventory",
      "read": {
        "description": "Look up stock levels.",
        "tools": ["lookup"],
        "scopes": ["api://inventory.example.org/Stock.Read"]
      },
      "write": {
        "description": "Reserve stock.",
        "tools": ["reserve"],
        "scopes": ["api://inventory.example.org/Stock.ReadWrite"]
      }
    }
  ],
  "supersedes": {
    "api://inventory.example.org/Stock.ReadWrite": "api://inventory.example.org/Stock.Read"
  }
}
```

Each group needs a unique ID, a label and at least one level. An optional `section` string puts related groups together in a collapsible section. It does not grant access. Users can expand **API scopes** to see the permissions for each level. Each level lists its description, unique tool names and **additional** scopes. Write includes read where available. A write-only group offers a separate yes/no choice. Never list a tool in multiple levels. Use `supersedes` only when your API treats the higher scope as sufficient for the lower one. Use `{}` if no scopes overlap. The server rejects an empty grant.

If your API requires a write-capable scope for a read tool, include that scope in the catalog's top-level `writeCapableReadScopes` array. The consent review calls out those permissions for the selected read levels. This disclosure does not change tool access.

The sidecar uses `readPreset` for reads only and `writePreset` whenever any write is selected. The write listener must also serve the read tools. If a preset has its own `tools` list, it must contain every tool that can be authorized on that route.

A final group with `"requiresAll": true` can hold tools that act across areas. Users must select it separately. The global shortcuts always clear this choice. Its read level requires read access to every other readable group. Its write level requires the highest available level in every other group. Keep general-purpose batch, search, download and dispatch tools out of individual groups unless the backend independently restricts their targets. Review actual operations and accepted arguments before assigning tools.

Grouped mode filters `tools/list` by exact name and checks `tools/call` against the same grant. The backend must return each list as one JSON response within the [proxy’s list size limit](../sidecar/src/http/proxy.ts). A streamed event list cannot be filtered and is rejected. The only other permitted methods are `initialize`, `notifications/initialized`, `server/discover` and `ping`. Prompts, resources and JSON-RPC batches are unavailable. Entra may include broader previously consented permissions in the backend token. The API remains responsible for enforcing data access and validating tool arguments.

### Client scope requests

A client can omit `scope` on `/authorize` or request the full advertised set to let the user choose among all available levels. A narrower space-separated list limits the form to complete choices whose effective scopes fit the request. For example, requesting only `api://inventory.example.org/Stock.Read` in grouped mode offers lookups alone. Unknown scopes and requests that cannot be covered by complete choices fail with `invalid_scope`. A scope name cannot authorize a tool by itself.

The proxy returns the approved scope set in the token response. Omit `scope` when exchanging the authorization code. On refresh, omit `scope` or send that same set. Start a new authorization to request different access.

### Ticketed downloads

`PASSTHROUGH` defaults to `[]`. It enables unauthenticated GET downloads with a bearer ticket, for example `[{"path":"/download","origins":["http://127.0.0.1:3100"]}]`. Only a single `t` parameter with 43 URL-safe token characters is accepted. Use dedicated origins separate from MCP, issue unpredictable short-lived tickets, and validate and consume them at the backend. A 404 advances to the next origin. The proxy cannot redeem PUT upload links on these routes.

### Client registration

By default a client can publish an HTTPS Client ID Metadata Document (CIMD). Open discovery lets unfamiliar clients initiate sign-in. Restrict `ALLOWED_CIMD_CLIENTS` to canonical HTTPS document URLs where possible. An entry ending in `/` matches a prefix. A public client ID cannot prove which app initiated the request. Approve only connections you started yourself. Check the client ID and return destination before approving access.

Redirects must match exactly, with one exception for resolved CIMD clients. A native app can register `http://127.0.0.1/callback` or `http://[::1]/callback` without a port and supply a canonical runtime port, for example `http://127.0.0.1:49152/callback`. Removing only the port must reproduce the registered URI byte for byte, including address family, path, query and encoding. Port zero is rejected. Fixed ports, `localhost`, HTTPS and private schemes still require exact matches.

The consent page shows the full loopback URI. The client must submit that same URI including the port, together with its S256 PKCE verifier, when exchanging the code. Never share the return URL.

After sign-in, the proxy replaces the initial transaction cookie with a sealed proof valid for ten minutes. Viewing and submitting the form require the proof in the same browser. Cancel returns `access_denied` to the validated client redirect. For an expired or invalid request, close the window and start a new connection from the trusted client. Do not resubmit a stale page or reuse a callback URL. The authorization code is single-use and expires after 60 seconds.

Roll out policy changes to every replica. The proxy binds the grant to a policy version and the approved selection. Existing unversioned grants require a new sign-in. Changing the catalog, preset origins or tools, allowed or discovered scopes, public URL, Entra client ID, absolute grant lifetime or guest policy can invalidate outstanding approvals, codes and grants. On next use, a removed client or a grant that no longer matches policy loses access, including cached sessions and refresh retries during the grace period. For urgent removal, [revoke the grant family](deploying-m365mcp.md#inspect-and-revoke-grants) as well.

`ALLOW_DCR=false` keeps dynamic registration off. Enabling it adds `POST /register` for public clients with a sealed one-day registration. This is a separate path outside the CIMD allowlist. Dynamically registered redirects always require an exact match, including the port. HTTPS and local HTTP redirects are supported. Only add trusted dotted private schemes to `PRIVATE_REDIRECT_SCHEMES` when needed.

### Sign-in limits and security events

The proxy groups callers by IPv4 address or IPv6 /64. New sign-ins and registrations share one quota. Returning callbacks have a separate quota after validation of the sealed state, browser cookie and policy. When the public request bucket fills, the proxy reserves separate capacity for requests with locally verifiable credentials. It caps each grant at 60 MCP requests per minute and each source at 15 downloads per minute. A reverse proxy in front of `TRUSTED_PROXY_MODE=none` causes all clients behind that proxy to share a source quota. Distributed traffic, shared storage limits and clients sharing an upstream listener can still cause throttling. Use a trusted edge for additional traffic controls if exposure to distributed abuse is a concern.

The proxy writes HTTP status to the console. Fixed event names distinguish consent approval, cancellation, issuance, refresh, revocation requests and replay-triggered revocation. Events omit account, tenant, client and object identifiers. A decision records the user's choice and a separate issuance event confirms a successful exchange. A revocation request alone does not establish that a token was valid. Treat these records as sensitive. Configure retention, access control and alerting separately if required.

## Docker Compose example

This example uses an existing HTTPS inventory backend and a host TLS proxy. Set `SIDECAR_IMAGE` to a verified digest reference. Inject credentials and identifiers from a secret manager. Set `INVENTORY_SCOPE` to the API's full delegated scope and `SUBJECTS` to the approved pairs. Replace the example hosts with your own.

```yaml
services:
  auth:
    image: "${SIDECAR_IMAGE:?required}"
    platform: linux/amd64
    ports:
      - "127.0.0.1:8080:8080"
    environment:
      PUBLIC_BASE_URL: https://mcp.example.org
      ALLOWED_HOSTS: mcp.example.org
      ENTRA_CLIENT_ID: "${ENTRA_CLIENT_ID:?required}"
      ENTRA_CLIENT_SECRET: "${ENTRA_CLIENT_SECRET:?required}"
      AZURE_TENANT_ID: "${AZURE_TENANT_ID:?required}"
      AZURE_CLIENT_ID: "${AZURE_CLIENT_ID:?required}"
      AZURE_CLIENT_SECRET: "${AZURE_CLIENT_SECRET:?required}"
      COSMOS_ENDPOINT: "${COSMOS_ENDPOINT:?required}"
      COSMOS_DATABASE: sessions
      MASTER_KEYS: "${MASTER_KEYS:?required}"
      ALLOWED_SUBJECTS: "${SUBJECTS:?required}"
      ALLOWED_SCOPES: "${INVENTORY_SCOPE:?required}"
      ENTRA_SCOPES: "${INVENTORY_SCOPE:?required}"
      PRESETS: '[{"name":"Lookup","origin":"https://inventory.example.org","tools":["lookup"]}]'
```

Forward HTTPS to loopback port 8080 without rewriting paths. On Azure Container Apps, use target port 8080 and the UAMI option instead of both secret credentials. Keep one replica initially. Adapt [the container module](../infra/modules/aca.bicep) to replace its Graph lock, presets and upstream containers. Supply your own `PERMISSION_GROUPS` or omit it for preset-only access. Remove download routes you do not need.

Check `GET /healthz` for liveness and `GET /readyz` for initialization. Readiness alone does not exercise storage. Connect a CIMD-capable client to the public `/mcp` URL using authorization code with S256 PKCE. Verify sign-in, consent, lookup, a 403 for a disallowed tool, token refresh and revocation. Use the [operator CLI](deploying-m365mcp.md#inspect-and-revoke-grants) to confirm grant state.
