# Protect a remote MCP server with Entra ID

Use this sidecar when your backend accepts a delegated Entra bearer token on `POST /mcp`. The sidecar accepts one JSON-RPC 2.0 object per request, replaces the client token with the delegated token and streams the response. A stdio server, a server requiring a separate GET stream or a backend expecting its own API key needs an adapter.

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
- `MCP_BODY_LIMIT_BYTES` defaults to 10485760. Align ingress limits with this value. The proxy admits four concurrent MCP requests per grant before storage access. Each replica reserves up to 16 MiB of request bodies across grants, or one maximum-sized request if you raise the limit above 16 MiB. A chunked request reserves its full configured maximum. Exceeding concurrent capacity returns 429. An oversized body returns 413. Leave memory for parsing, serialization and runtime overhead.

### Scopes and presets

`ALLOWED_SCOPES` is mandatory. Use space- or comma-separated delegated scope names. By default each preset reads `scopes_supported` from its origin's `/.well-known/oauth-authorization-server` during startup. Discovery must return a nonempty subset of the allowlist. The client sees the union. To skip discovery, set `ENTRA_SCOPES` to a permitted list that applies to **every** preset. Use scopes for a single resource per request.

The proxy appends `openid profile offline_access` after the API scopes for incremental consent and renewal. Entra requires [the profile scope for the immutable object ID](https://learn.microsoft.com/en-us/entra/identity-platform/id-token-claims-reference). Keep those OpenID scopes separate from the API scope allowlist.

`PRESETS` is a JSON array of unique display names and origins. Use HTTPS or HTTP on literal loopback. With one backend, put restricted presets first and give each an explicit `tools` list. For example, an inventory service could offer these choices.

```json
[
  {"name":"Lookup","origin":"https://inventory.example.org","tools":["lookup"]},
  {"name":"Manage","origin":"https://inventory.example.org","tools":["lookup","reserve"]}
]
```

The list checks `tools/call` by exact name. Other methods, including `tools/list`, can still reach the backend. Enforce resource access, alternate methods and tool arguments there. For stronger separation, run distinct backends exposing only their intended operations. Revoke existing grants before repurposing a preset name.

`PASSTHROUGH` defaults to `[]`. It enables unauthenticated GET downloads with a bearer ticket, for example `[{"path":"/download","origins":["http://127.0.0.1:3100"]}]`. Only a single `t` parameter with 43 URL-safe token characters is accepted. Use dedicated origins separate from MCP, issue unpredictable short-lived tickets, and validate and consume them at the backend. A 404 advances to the next origin.

### Client registration

By default a client can publish an HTTPS Client ID Metadata Document (CIMD). Open discovery lets unfamiliar clients initiate sign-in. Restrict `ALLOWED_CIMD_CLIENTS` to canonical HTTPS document URLs where possible. An entry ending in `/` matches a prefix. A public client ID cannot prove which app initiated the request. Approve only connections you started yourself. Check the client ID and return destination before approving a preset.

Redirects must match exactly, with one exception for resolved CIMD clients. A native app can register `http://127.0.0.1/callback` or `http://[::1]/callback` without a port and supply a canonical runtime port, for example `http://127.0.0.1:49152/callback`. Removing only the port must reproduce the registered URI byte for byte, including address family, path, query and encoding. Port zero is rejected. Fixed ports, `localhost`, HTTPS and private schemes still require exact matches.

The consent page shows the full loopback URI. The client must submit that same URI including the port, together with its S256 PKCE verifier, when exchanging the code. Never share the return URL.

After an allowed sign-in, the proxy replaces the initial transaction cookie with a sealed ten-minute proof. Both viewing and submitting the consent form require this proof before any storage read. Restart sign-in if the proof expires.

Roll out policy changes to every replica. On next use, the proxy rejects pending approvals and codes for removed clients. It revokes an existing grant family if the client loses access, its preset disappears, or that preset's discovered scope set changes. This includes cached sessions and refresh retries during the grace period. Users must sign in again after the policy permits access.

`ALLOW_DCR=false` keeps dynamic registration off. Enabling it adds `POST /register` for public clients with a sealed one-day registration. This is a separate path outside the CIMD allowlist. Dynamically registered redirects always require an exact match, including the port. HTTPS and local HTTP redirects are supported. Only add trusted dotted private schemes to `PRIVATE_REDIRECT_SCHEMES` when needed.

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

Forward HTTPS to loopback port 8080 without rewriting paths. On Azure Container Apps, use target port 8080 and the UAMI option instead of both secret credentials. Keep one replica initially. Adapt [the container module](../infra/modules/aca.bicep) to replace its Graph lock, presets and upstream containers and remove download routes you do not need.

Check `GET /healthz` for liveness and `GET /readyz` for initialization. Readiness alone does not exercise storage. Connect a CIMD-capable client to the public `/mcp` URL using authorization code with S256 PKCE. Verify sign-in, consent, lookup, a 403 for a disallowed tool, token refresh and revocation. Use the [operator CLI](deploying-m365mcp.md#inspect-and-revoke-grants) to confirm grant state.
