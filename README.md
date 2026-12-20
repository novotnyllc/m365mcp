# Productivity Connector for Microsoft 365 and Scope Ferry

This repository holds two independent MCP servers that run on Cloudflare Workers. Each one signs a person in with Microsoft Entra ID and acts only with the delegated permissions that person switched on for one connection.

| Deployable | Purpose | Source | Entra display name |
| --- | --- | --- | --- |
| Productivity Connector for Microsoft 365 | Gives an MCP client reviewed Microsoft Graph operations on the signed-in user's own data | [apps/m365](apps/m365) | Productivity Connector |
| Scope Ferry | Carries a user's delegated Entra permissions to one private MCP backend. It ships with a synthetic sample backend | [apps/scope-ferry](apps/scope-ferry) | Sample Workspace |

Deploy either one alone. They share the [broker package](packages/broker) and nothing at runtime. Each has its own Worker, storage, keys, policy and Entra registration. Publisher information belongs in the Entra publisher field and stays out of both display names.

```mermaid
flowchart LR
    Client["MCP client"]
    Entra["Microsoft Entra ID"]
    subgraph PC["Productivity Connector for Microsoft 365"]
        M365["Worker and grant store"]
    end
    subgraph SF["Scope Ferry"]
        Ferry["Worker and grant store"]
    end
    Graph["Microsoft Graph"]
    Backend["Private MCP backend"]
    Client -->|"opaque MCP bearer"| M365
    Client -->|"opaque MCP bearer"| Ferry
    M365 <-->|"sign-in and federated token exchange"| Entra
    Ferry <-->|"sign-in and federated token exchange"| Entra
    M365 -->|"selected delegated scopes"| Graph
    Ferry -->|"selected delegated scopes"| Backend
```

## How access is decided

- **The client credential selects the account.** Each connection has its own credential and its own grant. No tool argument switches accounts.
- **An administrator sets the ceiling.** Tenant approval covers the reviewed delegated permission list once for each client application. [Individual consent](docs/individual-consent.md) is available when approval must stay with one member.
- **Every connection starts with all choices off.** The user switches on individual choices during sign-in, and only the matching scopes are requested.
- **Each change needs its own approval.** A write permission lets the client propose a change. The user reviews the exact proposal in the browser and approves it once.
- **Two clients are accepted.** The broker pins Codex for ordinary use and Connection check for short operator checks. A client identifier is a self-declared name. Access always comes from the user's sign-in and consent.
- **No client secret exists.** The Worker proves its identity to Entra with a Cloudflare-issued OIDC token and a federated credential. The application registration has no password or certificate.

The [architecture overview](docs/architecture.md) shows the full sequence.

## Two selections

The Productivity Connector is compiled with one of two selections. A request, a binding or a tenant policy cannot add operations to either one.

| Selection | Entry point | Contents |
| --- | --- | --- |
| Default | [apps/m365/src/index.ts](apps/m365/src/index.ts) | Outlook mail in the signed-in user's own mailbox. Six choices cover reading and five separately approved changes |
| Expanded | [apps/m365/src/release.ts](apps/m365/src/release.ts) | Ten service groups. They are Calendar, Excel, Files, Mail, Meetings, OneNote, People, SharePoint, Tasks and Teams. Each read and each change is its own choice |

The checked-in Worker configuration serves the default. The expanded selection is an opt-in candidate that an operator qualifies and enables deliberately. Neither selection covers all of Microsoft Graph, and anything absent from the generated inventory is unavailable.

```mermaid
flowchart LR
    Source["Reviewed reads and changes"] --> Default["Default selection"]
    Source --> Expanded["Expanded selection"]
    Expanded --> Inventory["Offline policy inventory"]
    Inventory --> Compare["Scope fingerprint compared with the installer"]
    Default --> Worker["Worker build"]
    Expanded -. opt-in entry point .-> Worker
```

Print the expanded inventory from a checkout. The command reads no account and uses no network.

```sh
node apps/m365/scripts/release-policy.mjs --markdown
node apps/m365/scripts/release-policy.mjs --json
```

The summary counts choices for each group. The JSON lists every choice with its Microsoft permissions and prerequisites. [Permissions and coverage](docs/permissions.md) explains both, and the documentation quotes no totals because the generated output is the reference.

The test suites use synthetic data. Live federation, tenant consent and client behavior need verification in each installation, and the linked guides mark the checks that are still pending. This repository publishes no hosted service.

## What a session looks like

A client sees three tools. `get_me` returns the connected profile. `microsoft365_discover` lists what this connection may do, and `microsoft365_execute` runs one discovered operation.

```json
{"task": "Add a contact"}
```

Sent to `microsoft365_discover`, this returns the matching operation when its choice is on. When the choice is off the reply names the choice and tells the user to reconnect and select it. Nothing runs in either case. [Choose access and approve a change](docs/consent.md) has complete examples, including refusals.

## Where to start

| You are | Start with | Then |
| --- | --- | --- |
| Connecting a client to an existing installation | [Choose access and approve a change](docs/consent.md) | [Permissions and coverage](docs/permissions.md) |
| A tenant administrator reviewing consent | [Choose the authorization boundary](docs/setup.md#choose-the-authorization-boundary) | [Individual consent](docs/individual-consent.md) |
| An operator installing or running a deployment | [Enroll a closed deployment](docs/setup.md) | [Deploy](docs/deploy.md), [operate](docs/operations.md) and [recover](docs/recovery.md) |
| Inspecting what a build can request | [Permissions and coverage](docs/permissions.md) | [Release policy inventory](apps/m365/scripts/README.md) |
| Qualifying an MCP client | [Client qualification](docs/clients.md) | [Optional JavaScript mail reads](docs/programs.md) |
| Putting your own MCP backend behind Scope Ferry | [Scope Ferry](docs/scope-ferry.md) | [Adapt another MCP backend](docs/scope-ferry.md#adapt-another-mcp-backend) |
| Reviewing security | [Security policy](SECURITY.md) | [Microsoft 365 model](docs/security/m365.md) and [shared broker model](docs/security/scope-ferry.md) |

## Develop

Use Node 26 from the repository root. These commands need no tenant, cloud account or credentials.

```sh
npm ci --ignore-scripts
npm run lint
npm test
npm run build
```

| Path | Contents |
| --- | --- |
| [apps/m365](apps/m365) | Productivity Connector Worker, consent screens and MCP tools |
| [apps/scope-ferry](apps/scope-ferry) | Scope Ferry Worker and backend policy |
| [packages/broker](packages/broker) | Shared OAuth broker, grant store and approval screens |
| [packages/graph](packages/graph) | Reviewed Graph catalog, pinned routes and transport |
| [scripts](scripts) | Entra setup, catalog checks, build and the sample backend |

Released under the [MIT license](LICENSE). Bundled packages and icons are listed in the [third-party notices](THIRD-PARTY-NOTICES.md).
