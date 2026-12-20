# Scope Ferry

Scope Ferry is the sign-in broker in [packages/broker](../packages/broker), used on its own. It gives any MCP server on Cloudflare Workers the same Entra sign-in, scope selection and encrypted grant store that the Productivity Connector uses. It needs no Microsoft Graph code.

The repository includes a private sample, [apps/scope-ferry](../apps/scope-ferry) with a [synthetic backend](../scripts/fixtures/backend). The sample is for development and tests. No public demonstration exists.

```mermaid
flowchart LR
    Client["MCP client"] -->|"opaque MCP bearer"| Server["Your Worker with the broker"]
    Server <-->|"sign-in and federated token exchange"| Entra["Microsoft Entra ID"]
    Server -->|"request with the user's delegated token"| API["Your protected API"]
```

## What you supply

| Option | Purpose |
| --- | --- |
| `name` | The name shown on the sign-in page |
| `audience` | The identifier of the API whose delegated scopes you request |
| `scopes` | A list of `{id, label, description}` entries offered on the scope page |
| `handle(request, grant)` | Your MCP handler. It runs after the broker has authenticated the connection |

The broker handles OAuth metadata, the two pinned clients, PKCE, the Entra sign-in, the scope page, token storage, rotation and revocation. Your handler receives a grant with `scopes`, `identity` and `profileId`. It calls `grant.dispatch(prepare)` to make a request with the user's delegated token, and `grant.recheck()` to confirm the connection is still valid before releasing a result. Your handler decides what a request may do. Your API must validate the token it receives.

## What you operate

- An Entra web registration for the server and an API registration that exposes your scopes. The [setup script](../scripts/setup-entra.ts) has `--kind ferry` and `--kind backend` for the sample.
- A Worker with a SQLite Durable Object, a Workers OIDC binding for `api://AzureADTokenExchange` and the `BROKER_KEYS` and `BROKER_POLICY` secrets. The [policy](setup.md#write-the-policy) format is the same, with your scope names.
- A federated credential that trusts your Worker, attached as in [setup](setup.md#attach-the-worker-identity).

## Run the sample locally

```sh
npm ci --ignore-scripts
node --test "packages/broker/test/*.test.*" "apps/scope-ferry/test/*.test.*"
npm run build
```

These use synthetic identity providers and need no tenant.

## Limits

The broker authenticates users and stores their tokens. It does not judge what your handler does with them. The [security notes](security.md) for clients, identity, scopes and tokens apply equally here.
