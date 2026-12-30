# Architecture

This page describes Connector for M365 as an example of a complete server on [the proxy](../proxy/index.md).

- **For any server on the proxy,** read [Sign-in](#sign-in) and [Clients](#clients). The components are the same too, with your own API in place of Microsoft Graph and one Entra application for each of your levels. Picking the lowest level is the connector's own rule. The proxy uses the level that your [`resolve`](../proxy/reference.md#options) callback returns, if the person's organization offers it.
- **For the connector only,** read [A request](#a-request), [What limits access](#what-limits-access) and [Discovery metadata](#discovery-metadata).

The connector is one Cloudflare Worker with one SQLite Durable Object. It signs users in with Microsoft Entra ID, stores each user's delegated tokens encrypted, and forwards Graph requests on their behalf.

## Components

```mermaid
flowchart TB
    accTitle: Components of the connector
    subgraph Device["User device"]
        Client["MCP client and model"]
        Browser["Browser"]
    end
    subgraph Cloudflare["Operator's Cloudflare account"]
        Worker["Connector Worker"]
        Store[("Durable Object with encrypted grants")]
        Secrets["Secret bindings for storage keys and policy"]
        Oidc["Workers OIDC issuer"]
    end
    subgraph Microsoft
        Entra["Three Entra ID registrations with a federated credential"]
        Graph["Microsoft Graph"]
    end
    Client -->|"opaque MCP bearer"| Worker
    Browser -->|"sign-in and choices"| Worker
    Worker --- Store
    Secrets -.-> Worker
    Oidc -->|"short-lived assertion"| Worker
    Worker -->|"assertion in place of a secret"| Entra
    Entra -->|"delegated token"| Worker
    Worker -->|"one request"| Graph
```

| Credential | Held by | Purpose |
| --- | --- | --- |
| Opaque MCP bearer | The MCP client | Selects one connection. It carries no Microsoft token. The Worker stores a digest of it and accepts it only if the encrypted connection record lists that digest |
| Workers OIDC assertion | The Worker, at run time | Authenticates the Worker to Entra |
| Delegated access and refresh tokens | The encrypted grant store | Call Graph for one user. No tool returns them |
| Storage keys and policy | Worker secret bindings | Encrypt stored state and list invited tenants, members and allowed permissions |

The application registrations have no password or certificate, and the repository contains no credential.

## Sign-in

```mermaid
sequenceDiagram
    accTitle: Sign-in
    autonumber
    actor User
    participant Client as MCP client
    participant Worker as Connector Worker
    participant Entra as Microsoft Entra ID
    Client->>Worker: Authorization request with PKCE
    Worker->>Entra: Sign-in for identity with the Read-only application
    Entra-->>Worker: Tenant and member
    Worker->>Worker: Check invitation and tenant policy
    Worker-->>User: One page of choices
    User->>Worker: Tick what the client can use and Connect
    Worker->>Entra: The level for these choices (the connector picks the lowest that covers them)
    Entra-->>Worker: Authorization code
    Worker->>Entra: Redeem with a Workers OIDC assertion
    Entra-->>Worker: Delegated tokens
    Worker->>Worker: Require the same user and exactly that level's scopes in the response, then encrypt and store
    Worker-->>Client: Code, then an opaque MCP bearer
```

The first trip to Microsoft requests only `openid` and `profile` and leads only to the page. It can never create a connection. MCP guidance says to set `state` after the user approves. This connector sets it earlier because the page needs a verified account, and the second trip uses a new `state`, `nonce` and PKCE verifier.

The application for the second trip comes from the encrypted sign-in record. Nothing in the callback can select it. The connection stores that application and one Microsoft token pair, and always renews with the same application. At sign-in and at each renewal, the proxy compares the `scope` field in Entra's response with the level's list. See [access levels](../m365/permissions.md#the-levels).

## A request

```mermaid
sequenceDiagram
    accTitle: A request to Microsoft Graph
    participant Client as MCP client
    participant Worker as Connector Worker
    participant Graph as Microsoft Graph
    Client->>Worker: microsoft365_execute with method, path, query, headers and body
    Worker->>Worker: Check the connection, invitation and policy
    Worker->>Worker: Validate the path, headers and size, and compare the request with the user's choices
    Worker->>Graph: One request with the user's token
    Graph-->>Worker: Status, headers and body
    Worker-->>Client: The same status and body, without tokens
```

The Worker sends each request once and never retries. A file or large result returns a [single-use link](../clients/tools.md#files-and-large-results) instead, and opening the link repeats that read and streams it. The Worker works out which [choices](../m365/permissions.md#what-a-user-can-turn-on) a request needs from its address and, for some requests, its body. Microsoft Graph decides whether the user's scopes and the user's own permissions allow it.

## What limits access

| Limit | Set by | Effect |
| --- | --- | --- |
| Level check | The proxy, from the configured levels | At sign-in and renewal, the workload scopes that Entra reports for the delegated grant must equal the level's list. The application registration lists the same permissions for consent, and does not enforce this by itself |
| Consent | A tenant administrator or, where the tenant allows it, the user | Microsoft's approval of those scopes for the organization or person |
| Tenant policy | The operator | Invited tenants and members. M365 offers the same levels to everyone invited |
| Choices | The user, for each connection | What the connector lets through, and the lowest level that covers it. The level sets the application used for sign-in and renewal, and so the permissions requested. It can hold more than the user chose |
| The user's own access | Microsoft 365 | Graph returns only what this person can already reach |

The connector adds one fixed rule. It refuses requests that it recognizes, from the address or a JSON body, as creating, changing or deleting a [subscription](../m365/permissions.md#subscription-changes-are-blocked-at-every-level), for every connection. The rule has [known limits](../security/threat-model.md#c-07). The connector has no approval step for writes. The MCP client decides when to ask the user before a write.

## Clients

The proxy, called the broker in the code, keeps no list of accepted clients. A client must be a public OAuth client that uses PKCE with S256, and it must support an MCP protocol version that the server's handler accepts. The connector accepts 2026-07-28, 2025-11-25 and 2025-06-18. A client identifies itself in one of two standard ways.

| Method | How it works |
| --- | --- |
| [Client ID Metadata Document](https://datatracker.ietf.org/doc/draft-ietf-oauth-client-id-metadata-document/) | The identifier is an HTTPS URL. The broker reads the document there for each sign-in. It must name itself and list the return address |
| [Dynamic registration](https://www.rfc-editor.org/rfc/rfc7591) | The client posts its name and return addresses to `/register`. The identifier it receives contains the encrypted registration, so nothing is stored |

A return address must match exactly. An HTTP loopback address may use a different port because native apps choose one when they start. Plain HTTP is accepted only for loopback. Browser-based clients can call the metadata, registration, token and MCP endpoints from any origin. Those endpoints never read cookies.

Every client gets a short-lived code, short-lived access tokens and a refresh token that changes at each use. Credentials are bound to the client that obtained them. The proxy reference lists [all lifetimes and limits](../proxy/reference.md#lifetimes-and-limits).

A client identifier is a public, self-declared name. Matching one authenticates nothing. Access comes from the invited user signing in and choosing what to allow. The self-declared name, the host of the metadata document if there is one, and the full return address are under Technical details on that page.

## Discovery metadata

The discovery index pairs Microsoft Graph OpenAPI methods and paths with delegated work account permissions (`DelegatedWork`). For default drives, the generator also checks equivalent path templates against the permission data. Discovery filters the index by the scopes of the abilities the user turned on, which can be fewer than the scopes in Microsoft's token. It also leaves out a route that needs an ability the user left off. Execution does not use the index.

To refresh the index offline, put `devx-permissions.json`, `v1.0.yaml` and `beta.yaml` from the [Microsoft sources](https://github.com/novotnyllc/m365mcp/blob/main/THIRD-PARTY-NOTICES.md) in one directory. When updating an input, review its revision and SHA-256 pin in the [generator](https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/generate.mjs). Run `node packages/graph/generate.mjs <directory>` from the repository root, review the changes and run `npm test`. Normal builds use the checked-in index.

## Optional JavaScript reads

A build can include an isolated interpreter that runs a short program making GET requests through the same request path. The default build leaves it out entirely. See [JavaScript reads](programs.md).

## What this leaves unproven

These diagrams describe the code in this repository. Tests use synthetic identity providers and synthetic data. Federation, consent and client behavior need verification in each installation.
