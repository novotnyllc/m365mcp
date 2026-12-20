# Entra MCP starter template

This directory is an optional starting point for building your own MCP server with Microsoft Entra sign-in on Cloudflare Workers. It is separate from the Productivity Connector for Microsoft 365, and nothing in the connector depends on it. Skip it unless you want to put a different API behind the same sign-in broker.

The template has two local Workers.

| Directory | Role |
| --- | --- |
| [gateway](gateway) | An MCP server that uses the [broker](../../packages/broker) for sign-in, scope selection and token storage |
| [backend](backend) | A synthetic protected API that the gateway calls with the user's delegated token |

```mermaid
flowchart LR
    Client["MCP client"] -->|"opaque MCP bearer"| Gateway["gateway Worker with the broker"]
    Gateway <-->|"sign-in and federated token exchange"| Entra["Microsoft Entra ID"]
    Gateway -->|"private binding with the user's delegated token"| Backend["backend Worker"]
```

Both Workers use synthetic data. Their Wrangler configurations are closed, with no public route. No hosted copy of this template exists.

## Build and test locally

Use Node 26 from the repository root. No tenant or cloud account is needed.

```sh
npm ci --ignore-scripts
npm test
npm run build:example
```

`npm run build:example` writes `dist/examples/entra-mcp/gateway/index.js` and `dist/examples/entra-mcp/backend/index.js`. The default `npm run build` builds only the connector and leaves this template out.

## What the broker does for you

The broker handles OAuth metadata, the pinned clients, PKCE, the Entra sign-in, the scope page, encrypted token storage, rotation and revocation. You supply four options.

| Option | Purpose |
| --- | --- |
| `name` | The name shown on the sign-in page |
| `audience` | The identifier of the API whose delegated scopes you request |
| `scopes` | A list of `{id, label, description}` entries offered on the scope page |
| `handle(request, grant)` | Your MCP handler, called after the broker has authenticated the connection |

The grant has `scopes`, `identity` and `profileId`. Call `grant.dispatch(prepare)` to make a request with the user's delegated token and `grant.recheck()` to confirm the connection is still valid before releasing a result. Your handler decides what a request may do, and your API must validate the token it receives.

## Adapt it

1. Replace the backend with your API, or point the gateway at an API you already run.
2. Replace the scope list and the handler in the gateway.
3. Register your own Entra applications. The [setup script](../../scripts/setup-entra.ts) accepts `--kind backend` and `--kind gateway` for this template, with `--backend-app-id` on the gateway. It follows the same plan, digest and apply steps as the [connector setup](../../docs/setup.md).
4. Deploy each Worker closed with its own SQLite Durable Object, a Workers OIDC binding for `api://AzureADTokenExchange` and the `BROKER_KEYS` and `BROKER_POLICY` secrets. The policy format is the one in the [connector setup](../../docs/setup.md#write-the-policy), with your scope names.

Use names, origins, registrations and storage that belong only to your server. Share none of them with a connector installation.

## Limits

The broker authenticates users and stores their tokens. It does not judge what your handler does with them. The connector's [security overview](../../docs/security.md) for clients, identity, scopes and tokens applies here as well. The template is a starting point and has had no deployment qualification.
