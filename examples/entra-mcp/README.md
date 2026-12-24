# Entra MCP starter template

This directory is an optional starting point for building your own MCP server with Microsoft Entra sign-in on Cloudflare Workers. It is separate from Connector for M365, and nothing in the connector depends on it. Skip it unless you want to put a different API behind the same sign-in broker.

The template has two local Workers.

| Directory | Role |
| --- | --- |
| [gateway](gateway) | An MCP server that uses the [broker](../../packages/broker) for sign-in, access levels and token storage |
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
npm run test:example
npm run build:example
```

`npm run build:example` writes `dist/examples/entra-mcp/gateway/index.js` and `dist/examples/entra-mcp/backend/index.js`. The default `npm run build` builds only the connector and leaves this template out.

## What the broker does for you

The broker handles OAuth metadata, client metadata and registration, PKCE, the Entra sign-in, the access page, encrypted token storage, rotation and revocation. You supply six options.

| Option | Purpose |
| --- | --- |
| `name` | The name shown on the sign-in page |
| `audience` | The identifier of the API whose delegated scopes you request |
| `levels` | A list of `{id, clientId, scopes}` entries, least access first. Each has its own Entra application. The example has one |
| `renderChoices` | Returns the HTML for the choices, as inputs named `choice` |
| `resolve(chosen)` | Turns the submitted choices into `{level, selected}`, or returns nothing to refuse them. The broker shows the page again when nothing was chosen |
| `handle(request, grant)` | Your MCP handler, called after the broker has authenticated the connection |

The grant has `level`, `selected`, `scopes`, `identity` and `profileId`. Call `grant.dispatch(prepare)` to make a request with the user's delegated token and `grant.recheck()` to confirm the connection is still valid before releasing a result. Your handler decides what a request may do and must enforce any choice finer than a level, and your API must validate the token it receives.

## Adapt it

1. Replace the backend with your API, or point the gateway at an API you already run.
2. Replace the levels, their description and the handler in the gateway.
3. Fill in the placeholders in each Wrangler configuration with your own names and identifiers.

The repository's setup script and guides cover the connector only. Registering Entra applications for your own server, deploying it and operating it are your work. Use names, origins, registrations and storage that belong only to your server.

## Limits

The broker authenticates users and stores their tokens. It does not judge what your handler does with them. The connector's [security overview](../../docs/security.md) for clients, identity, scopes and tokens applies here as well. The template is a starting point and has had no deployment qualification.
