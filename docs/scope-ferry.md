# Scope Ferry

Scope Ferry lets an MCP client use one private backend under a user’s delegated Entra permissions. Deploy it independently of Microsoft 365. The [gateway](../apps/scope-ferry/src/index.ts) and [sample backend](../scripts/fixtures/backend/index.ts) run without a Graph catalog or Graph workload token. The [registration procedure](setup.md) uses Microsoft Graph to configure Entra.

```mermaid
flowchart LR
    Client[MCP client] -->|Opaque MCP bearer| Ferry[Scope Ferry Worker]
    Ferry --> Authority[SQLite Durable Object]
    Authority -->|ENTRA_OIDC| Entra[Entra token endpoint]
    Entra -->|Delegated API token| Authority
    Authority -->|Private BACKEND binding| API[Protected MCP backend]
```

**Sample Workspace** is the demonstration product. Its name appears on the sign-in and consent pages and in MCP `serverInfo.title`. Clients that display the technical `serverInfo.name` see `scope-ferry`. Both sample calls use synthetic data. The write changes nothing.

| Tool | Exact arguments | Local right | Delegated scope | Text result |
| --- | --- | --- | --- | --- |
| `fixture_read` | `{"target":"sample"}` | `fixture.read` | `Fixture.Read` | `sample` |
| `fixture_write` | `{"target":"sample","value":"probe"}` | `fixture.write` | `Fixture.Write` | `simulated` |

## Run locally

Use Node 26 and npm from a clean repository root. These commands install the selected workspaces and root development tools, run synthetic tests and build both Workers without deploying them. No global Wrangler, tenant or cloud credentials are required.

```sh
npm ci --ignore-scripts --include-workspace-root --workspace @m365mcp/broker --workspace @m365mcp/scope-ferry
node --test "packages/broker/test/*.test.*" "apps/scope-ferry/test/*.test.*" "scripts/fixtures/backend/*.test.ts"
./node_modules/.bin/wrangler deploy --dry-run --config scripts/fixtures/backend/wrangler.jsonc --outdir "$PWD/dist/workers/backend"
./node_modules/.bin/wrangler deploy --dry-run --config apps/scope-ferry/wrangler.jsonc --outdir "$PWD/dist/workers/scope-ferry"
```

The [workerd test](../apps/scope-ferry/test/binding.test.mjs) uses SQLite, private service bindings and synthetic identity providers. It exercises two grants with the same upstream bearer, renewal of the narrower grant, revocation and rejection of a sibling Worker with identical binding properties.

## Deploy with access closed

1. Follow [Entra setup](setup.md) for `backend` and `ferry` only. Use separate API and Web registrations. The Web callback is `ISSUER/oauth/callback`. The client connects to `ISSUER/mcp` with scope `mcp`. Use a dedicated HTTPS origin without a trailing slash.
2. Follow the [deployment guide](deploy.md) and [fixture deployment order](setup.md#scope-ferry-private-backend). Deploy the private fixture first with public routes, previews and workers.dev disabled. Configure its API ID, broker client ID, tenant and invited member. The fixture allows one member in one tenant.
3. Deploy [Ferry](../apps/scope-ferry/wrangler.jsonc) with its own SQLite authority, `BROKER_KEYS` secret and closed `BROKER_POLICY`. Bind `BACKEND` to the fixture with `props.gateway` set to `scope-ferry`. Configure both RS256 [Worker OIDC bindings](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/). Entra trusts `ENTRA_OIDC` for `api://AzureADTokenExchange`. Configure the fixture to verify `BACKEND_OIDC` for `urn:scope-ferry:fixture`.
4. On Ferry, set `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` to its [verified deployed identity](deploy.md#verify-identity-and-bindings) and publish that version before inviting anyone. On the fixture, pin `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT` to the verified deployed Ferry identity and redeploy. Verify the chosen [consent mode](setup.md#choose-the-authorization-boundary), then qualify the route with an authorized synthetic member before opening ordinary access. Upgrading to `fixture-v2` retires earlier fixture grants. Verify old tokens fail and reconnect with new choices.

**Deployment check pending.** The dry run serialized `props.gateway`, but management API readback omitted it. Runtime delivery remains unverified. Keep the check in place. Require an authorized call through the deployed binding and the negative [SF4 checks](security/scope-ferry.md) before opening access. A sibling can copy binding properties.

## Check the sign-in experience

Host sign-in and consent on Ferry’s verified HTTPS origin. The [shared broker](../packages/broker/src/browser.ts) renders these pages independently of the MCP client and private backend. Before continuing to Microsoft, verify the browser origin and check the client, service and return address under **Connection details**.

Give each enrolled organization a recognizable name by setting `label` on its tenant entry in the private [broker policy](setup.md#configure-and-qualify-access), for example `"label": "Example Cooperative"`. Verify the name against that tenant’s ID and increment the policy version. After sign-in, check the signed-in member and organization under **Sample Workspace**. Expand **Account details** to compare the tenant ID. New connections start with all access off. Choose only **Read the sample**, review the request and confirm that the client sees only `fixture_read`.

The title and organization name are display labels. The broker checks the signed tenant and member IDs and binds each connection to its own grant. A tool call cannot choose a different account.

## Verify the private contract

```mermaid
sequenceDiagram
    participant G as Grant authority
    participant W as BACKEND_OIDC
    participant B as Private backend
    G->>G: Check method, arguments and current right
    G->>W: getToken()
    W-->>G: Fresh Worker assertion
    G->>G: Recheck grant and delegated scopes
    G->>B: Canonical call with both credentials
    B->>B: Verify Worker and user independently
    B-->>G: Fixed result
    G->>G: Validate result and recheck before release
```

Ferry accepts a single JSON-RPC POST of up to 16 KiB at `/mcp` and supports MCP `2025-06-18` and `2025-11-25`. It handles initialization, ping and filtered tool listings locally. Only an authorized `tools/call` reaches `BACKEND.fetch`. The URL `https://backend.invalid/mcp` identifies the request inside that binding. Never resolve it as a public endpoint. The [policy](../apps/scope-ferry/src/backend.ts) reconstructs one JSON-RPC POST with ID `1`, protocol `2025-11-25` and `X-Scope-Ferry-Contract: fixture-v2`. The fixture checks `Content-Type: application/json`, `Accept: application/json, text/event-stream`, exact byte length and exact request bytes. For example, the private read body is the following single line without a trailing newline.

```json
{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"fixture_read","arguments":{"target":"sample"}}}
```

Ferry rejects redirects and accepts only the exact HTTP 200 `application/json` result body. It restores the caller ID after validation.

```json
{"jsonrpc":"2.0","id":1,"result":{"content":[{"type":"text","text":"sample"}]}}
```

- **Worker identity.** Verify `X-Scope-Ferry-Identity` with the pinned account’s `/.well-known/jwks.json`. Require RS256, exact issuer, production `worker:<worker-id>` subject, fixture audience, `execution=deployed`, UUID `jti`, `nbf=iat` and `exp=iat+300`. Enforce token validity. A copied assertion can be replayed until expiry.
- **Delegated user.** Verify the `Authorization` bearer against the configured tenant’s signing keys and issuer restrictions. Require RS256, valid times, `https://login.microsoftonline.com/<tenant-id>/v2.0` as issuer, `ver=2.0`, the API client GUID as audience, the Ferry client ID as `azp`, invited `tid` and `oid`, member `acct=0`, user subject and the tool’s `scp` entry. Never accept a Graph or MCP bearer here.

## Adapt another MCP backend

Set `serverInfo.title` in the [backend policy](../apps/scope-ferry/src/backend.ts) to the name users recognize for your service. Keep `serverInfo.name` stable. Update the [consent copy](../apps/scope-ferry/src/index.ts) for English, Spanish and Japanese so the sign-in, choice and review pages describe the real effects of each right. Match the Entra Web registration’s display name, update the sample tests and verify the browser and MCP titles together after deployment. Keep these names under operator control. Never use tool responses or client metadata to brand the consent page.

1. Define each reviewed operation in the [rights table](../apps/scope-ferry/src/backend.ts). For example, a stock lookup could permit only `stock_read` with `{"warehouse":"demo"}`. Assign a stable local ID, revision, effect, delegated scopes and exact target limits. Derive listings and enforcement from the same rules. A second tool needs its own opt-in even if its scope matches.
2. Replace the fixture registration definitions, audience, service target and verifier together. Review [setup code](../scripts/setup-entra.ts) before using it with a different API. Implement bounded request validation and response projection for the new schema. Preserve `grant.dispatch` and the final recheck. Discard caller credentials and metadata. Never forward arbitrary URLs, batches or selectors.
3. Increment the contract revision at both ends after a contract change. Test identical upstream scopes, removed rights, malformed targets, sibling and preview identities, renewal, revocation and output leakage. Leave unreviewed effects disabled.

## Troubleshoot

- **401 at Ferry** — Check the resource URL and [client registration](clients.md). Reconnect after revocation or a contract change.
- **Hidden tool or `-32602`** — Compare the user’s selections, current tenant policy, proven scopes, exact arguments and read-only hints.
- **`Backend unavailable`** — Check binding properties, both OIDC audiences, issuer and subject pins, JWKS availability and wire revisions. Compare status codes and counts without logging headers, tokens or payloads. Keep access closed if checks fail and follow [recovery](recovery.md).
