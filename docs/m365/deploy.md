# Deploy the Worker

The connector is one Worker built from [apps/m365](https://github.com/novotnyllc/m365mcp/tree/main/apps/m365). Deploy it first with no route and nobody invited. Use a reviewed checkout, Node 26 and the locked Wrangler.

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

Set `APP=apps/m365` and [make a private copy of the configuration](../proxy/operate.md#keep-settings-out-of-git). In the copy, set `name` to your Worker's name and add the variables. The [template](https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/wrangler.jsonc) has no public route, no `workers.dev` address and no preview URLs.

```json
"vars": {
  "ISSUER": "https://connector.example.com",
  "ENTRA_CLIENT_ID": "33333333-3333-4333-8333-333333333333",
  "ENTRA_READ_CLIENT_ID": "11111111-1111-4111-8111-111111111111",
  "ENTRA_STANDARD_CLIENT_ID": "22222222-2222-4222-8222-222222222222"
}
```

| Setting | Kind | Value |
| --- | --- | --- |
| `BROKER` | SQLite Durable Object | Class `M365Broker`. Never share a namespace between installations |
| `ENTRA_OIDC` | Workers OIDC token | Audience `api://AzureADTokenExchange`, algorithm `RS256` |
| `ISSUER` | Variable | The connector's HTTPS origin, without a trailing slash |
| `ENTRA_CLIENT_ID` | Variable | The Elevated application's client ID. Never change it. Stored records and client registrations are bound to it |
| `ENTRA_READ_CLIENT_ID`, `ENTRA_STANDARD_CLIENT_ID` | Variables | The client IDs of the other two applications. All three must differ |

Keep the compatibility flags from the template. `global_fetch_strictly_public` sends lookups of client metadata in your own Cloudflare zone [through its public front door](../security/threat-model.md#p-23).

## Deploy closed

With `APP=apps/m365`, follow these two sections of the proxy guide.

1. [Create the secrets](../proxy/operate.md#create-the-secrets), which are a storage key and a policy with nobody invited.
2. [Deploy with nobody invited](../proxy/operate.md#deploy-with-nobody-invited). Note the issuer and subject that Wrangler prints, add them to the configuration and deploy again.

The Worker now has an identity that Entra can trust. Next, [open it to people](open.md).
