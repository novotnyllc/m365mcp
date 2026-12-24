# Deploy

The connector is one Worker built from [apps/m365](../apps/m365). Use a reviewed checkout, Node 26 and the locked Wrangler.

## Build and check

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
```

The build performs a Wrangler dry run and writes the bundle `index.js`, its source map and a short README to `dist/workers/m365`. It contacts no account and compiles no interpreter.

## Configure

Start from [apps/m365/wrangler.jsonc](../apps/m365/wrangler.jsonc). Keep a private copy for your installation with your Worker name and route. The template has no public route, no `workers.dev` address and no preview URLs.

| Binding | Kind | Value |
| --- | --- | --- |
| `BROKER` | SQLite Durable Object | Class `M365Broker`. Never share a namespace between installations |
| `ENTRA_OIDC` | Workers OIDC token | Audience `api://AzureADTokenExchange`, algorithm `RS256` |
| `ISSUER` | Variable | The connector's HTTPS origin, without a trailing slash, for example `https://connector-staging.example` for an optional staging installation |
| `ENTRA_CLIENT_ID` | Variable | The Elevated application's client ID from [setup](setup.md). Never change it. Stored records and client registrations are encrypted under it |
| `ENTRA_READ_CLIENT_ID`, `ENTRA_STANDARD_CLIENT_ID` | Variables | The client IDs of the other two applications. All three must differ |
| `ENTRA_OIDC_ISSUER`, `ENTRA_OIDC_SUBJECT` | Variables | The Cloudflare issuer and Worker subject that Entra trusts |
| `BROKER_KEYS` | Secret | `{"active": "<id>", "keys": {"<id>": "<32 random bytes, base64url>"}}` |
| `BROKER_POLICY` | Secret | The [policy](setup.md#write-the-policy) |

Generate keys privately and supply both secrets through native Worker secret bindings. Keep them out of shell history, logs and source control.

## Order of work

```mermaid
flowchart LR
    A["Register the three applications"] --> B["Deploy the Worker closed"]
    B --> C["Attach the Worker identity in Entra"]
    C --> D["Grant and verify consent"]
    D --> E["Bind the custom domain"]
    E --> F["Test with Connection check"]
    F --> G["Add tenants to the policy"]
```

1. Deploy with the closed policy and no route. Record the OIDC issuer and Worker subject from the deployment and compare them with your account.
2. Complete [setup](setup.md) through consent verification.
3. Bind a [custom domain](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/) equal to `ISSUER`. The MCP endpoint is `ISSUER/mcp`. `ISSUER/mcp/v2` is the same server, for clients that keep an old name or tool list for the first address.
4. Invite only one test member. Run the [Connection check](setup.md#operator-connection-check) once for each level, by turning on only reading, then calendar editing, then sending mail. Confirm the choices and permissions with `microsoft365_discover`, then test one read, renewal and revocation.
5. Confirm that a guest, an uninvited member and a member of another tenant are refused.
6. Keep invitations limited to the members who need this access.

## Verify

- `GET ISSUER/.well-known/oauth-authorization-server` returns metadata whose issuer equals `ISSUER`.
- `GET ISSUER/clients/connection-check.json` returns the Connection check document.
- An unauthenticated request to `ISSUER/mcp` returns 401 with a pointer to the resource metadata.
- No other hostname reaches the Worker.

Local builds and dry runs cannot show that federation, consent or routing work in your account. Test each on the deployed Worker.
