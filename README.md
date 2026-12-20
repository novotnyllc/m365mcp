# Productivity Connector for Microsoft 365

An MCP server on Cloudflare Workers that lets an MCP client call Microsoft Graph as the signed-in user. The user picks Microsoft Graph delegated scopes at sign-in, and the connector forwards each request to Graph with that user's token. The model never receives a Microsoft token.

The repository also contains the sign-in broker as a reusable library, with a private sample named Scope Ferry.

```mermaid
flowchart LR
    Client["MCP client and its model"] -->|"opaque MCP bearer"| Worker["Connector Worker"]
    Worker <-->|"sign-in and federated token exchange"| Entra["Microsoft Entra ID"]
    Worker -->|"method, path, query, headers and body with the user's delegated token"| Graph["Microsoft Graph"]
```

## How it works

- **Three tools.** `get_me` returns the connected profile. `microsoft365_discover` lists the scopes this connection holds and suggests Graph endpoints. `microsoft365_execute` sends one Graph request.
- **Access is a set of Graph scopes.** The sign-in page lists the scopes the operator allows for the organization. Every scope starts off, and none is added automatically. The connection can do whatever Microsoft Graph permits with the scopes the user selected.
- **Writes happen immediately.** A scope such as `Mail.Send` or any `.ReadWrite` scope lets the client send, create, change and delete through Graph without a further prompt from the connector. The MCP client is responsible for asking the user before a write.
- **One account for each connection.** The client's credential selects the account. No tool argument switches accounts.
- **No stored client secret.** The Worker authenticates to Entra with a Cloudflare OIDC token and a federated credential.

## Example

Ask what the connection can do.

```json
{"query": "messages list"}
```

`microsoft365_discover` returns the connection's scopes and matching endpoint hints. Then send a request with `microsoft365_execute`.

```json
{"path": "/v1.0/me/messages", "query": {"$top": 5, "$select": "subject,from,receivedDateTime"}}
```

The reply is `{status, headers, body}` exactly as Graph answered, including errors such as 403 when the connection lacks a scope. [Use the tools](docs/clients.md) has more examples.

## Read before enabling write scopes

Microsoft defines what each scope allows. `Files.ReadWrite` covers editing Excel workbooks, replacing files and deleting them. `Mail.ReadWrite` covers deleting mail. The connector applies no read-only restriction of its own. Select a `.Read` scope when reading is all you need. See [scopes and warnings](docs/permissions.md).

## Documentation

| You are | Start with |
| --- | --- |
| Connecting a client | [Sign in and choose scopes](docs/consent.md), then [use the tools](docs/clients.md) |
| A tenant administrator | [Scopes and warnings](docs/permissions.md) and [consent](docs/setup.md#grant-consent) |
| An operator | [Set up Entra](docs/setup.md), [deploy](docs/deploy.md) and [operate](docs/operations.md) |
| Reviewing the design | [Architecture](docs/architecture.md) and [security](docs/security.md) |
| Reusing the sign-in broker | [Scope Ferry](docs/scope-ferry.md) |

## Develop

Use Node 26 from the repository root. These commands need no tenant, cloud account or credentials.

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
```

| Path | Contents |
| --- | --- |
| [apps/m365](apps/m365) | The connector Worker, sign-in pages and MCP tools |
| [packages/graph](packages/graph) | Graph request transport, scope list and endpoint hints |
| [packages/broker](packages/broker) | Reusable OAuth broker and grant store |
| [apps/scope-ferry](apps/scope-ferry) | Private sample that uses the broker with another backend |
| [scripts](scripts) | Entra setup and build |

## Status and limits

Tests use synthetic data. This repository publishes no hosted service, and nothing here shows that a deployment exists or that a client or tenant has been qualified.

Released under the [MIT license](LICENSE). Bundled packages and icons are listed in the [third-party notices](THIRD-PARTY-NOTICES.md). Report vulnerabilities as described in [SECURITY.md](SECURITY.md).
