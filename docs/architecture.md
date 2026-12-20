# Architecture

The repository contains two deployables. The Productivity Connector for Microsoft 365 calls Microsoft Graph. Scope Ferry calls one private MCP backend and ships with a synthetic sample. Both use the same [broker](../packages/broker) code, and each installation has its own Worker, storage, keys, policy and Entra registration. See the [README](../README.md) for an introduction.

## Components and trust boundaries

```mermaid
flowchart TB
    subgraph Device["User device"]
        Client["MCP client"]
        Browser["Browser"]
    end
    subgraph Cloudflare["Cloudflare account of the operator"]
        Worker["Connector Worker"]
        Store[("SQLite Durable Object with encrypted grants")]
        Keys["Native secret bindings for state keys and policy"]
        Oidc["Workers OIDC token issuer"]
    end
    subgraph Microsoft["Microsoft Entra ID"]
        Registration["Application registration with a federated credential"]
        Consent["Tenant or individual delegated consent"]
    end
    Resource["Microsoft Graph or the private MCP backend"]
    Client -->|"opaque MCP bearer"| Worker
    Browser -->|"sign-in, choices and approvals"| Worker
    Worker --- Store
    Keys -.-> Worker
    Oidc -->|"short-lived Worker assertion"| Worker
    Worker -->|"assertion in place of a client secret"| Registration
    Consent -->|"upper limit on scopes"| Registration
    Registration -->|"delegated token for selected scopes"| Worker
    Worker -->|"reviewed operation only"| Resource
```

| Element | Productivity Connector for Microsoft 365 | Scope Ferry |
| --- | --- | --- |
| Source | [apps/m365](../apps/m365) | [apps/scope-ferry](../apps/scope-ferry) |
| Entra display name | Productivity Connector | Sample Workspace, a synthetic name for the sample |
| Resource | Microsoft Graph v1.0 with pinned routes | One private Worker reached through a service binding |
| Extra Worker identity | None | A second OIDC assertion that the backend verifies |
| Operation list | A [build-time selection](#build-time-selections) | [Backend policy](../apps/scope-ferry/src/backend.ts) |

Publisher information is recorded in the Entra publisher field. It is separate from both display names.

## Build-time selections

The operation list of the Productivity Connector is fixed when the Worker is built. Two entry points exist.

```mermaid
flowchart TB
    Registry["Reviewed reads and changes in packages/graph"]
    Registry --> Mail["Default mail catalog"]
    Registry --> Release["Expanded release selection"]
    Mail --> Index["src/index.ts, the configured entry point"]
    Release --> Opt["src/release.ts, an opt-in entry point"]
    Release --> Generator["release-policy.mjs"]
    Generator --> Json["JSON inventory with fingerprints"]
    Release --> Installer["setup-entra.ts with the release manifest"]
    Json -. scope fingerprint must match .- Installer
```

| Selection | Entry point | Groups |
| --- | --- | --- |
| Default | [src/index.ts](../apps/m365/src/index.ts) | Outlook mail with six choices |
| Expanded | [src/release.ts](../apps/m365/src/release.ts) | Calendar, Excel, Files, Mail, Meetings, OneNote, People, SharePoint, Tasks and Teams |

The [compiled selection](../apps/m365/src/release-selection.ts) is the only input to the expanded entry point, the [policy generator](../apps/m365/scripts/README.md) and the release manifest of the [setup script](../scripts/setup-entra.ts). A request, a binding or a tenant policy can narrow what a connection may do. None of them can add an operation. The checked-in [Worker configuration](../apps/m365/wrangler.jsonc) names the default entry point, and [setup](setup.md) describes the release manifest as an offline candidate.

The generator needs no account or network. Its inventory describes what a build could request. It cannot show that a deployment exists, that a tenant approved anything or what a user selected.

## Credentials

| Credential | Held by | Purpose |
| --- | --- | --- |
| Opaque MCP bearer | The MCP client | Selects one grant on one connector. It carries no Microsoft token |
| Workers OIDC assertion | Issued to the Worker at run time | Authenticates the Worker to Entra through a federated credential |
| Delegated access and refresh tokens | The encrypted grant store | Reach Graph or the pinned backend for one user. The MCP client never receives them |
| State keys and policy | Native Worker secret bindings | Encrypt stored state and list invited tenants and members |

The application registration has no password or certificate, and the repository contains no credential. The MCP client is a public client. The connector accepts two pinned client identifiers with PKCE and a loopback callback, described under [Clients](#clients). Dynamic client registration is disabled. Details are in [client qualification](clients.md).

## Clients

The broker accepts exactly two client identifiers. Both are fixed in the [broker source](../packages/broker/src/clients.ts). A client cannot register itself, and the broker never fetches a metadata document that a caller names.

```mermaid
flowchart LR
    Codex["Codex"] --> Pin{"Identifier matches one of two pins"}
    Check["Connection check"] --> Pin
    Other["Any other identifier"] --> Pin
    Pin -->|no| Denied["Rejected before sign-in"]
    Pin -->|yes| Review["User signs in and reviews choices on a page that names the client"]
    Review --> Grant["Grant bound to that client identifier"]
```

| Property | Codex | Connection check |
| --- | --- | --- |
| Identifier | `https://chatgpt.com/oauth/codex/client.json` | The issuer origin followed by `/clients/connection-check.json`, a document the broker serves |
| Use | Ordinary connections | A short check of the sign-in and token path by an operator |
| Loopback redirect | `127.0.0.1` or `localhost` with a port | `127.0.0.1` with a port |
| Longest grant life | 90 days, and 30 days without use | 2 hours from the code exchange. Refreshing never extends it |
| Stored credential digests | The original form | A separate form that includes the client identifier |
| Rollback to a build that knows only Codex | Grants remain, subject to current policy | Grants are retired during activation and need fresh consent after a later upgrade |

Both clients are native public clients that request the single scope `mcp`. Both use S256 PKCE, an exact redirect match, the same resource, a code valid for at most 60 seconds, access tokens of at most 15 minutes and a rotating refresh token. Neither receives extra rights. The choices a connection can use come only from tenant policy and the user's selection.

Each grant belongs to the client that obtained it. Codes, access tokens and refresh tokens are looked up through digests tied to that client, so a credential presented under the other identifier is unknown. Replacement requires proof of a grant held by the same client, and revocation applies to the presenting client's own credential.

**A client identifier is a name, and it is self-declared.** Both identifiers are public, and any local process can present either one. Matching a pin shows only that the request uses an identifier the broker recognizes. It does not authenticate the software, and it grants nothing. Access comes from the invited user signing in with Microsoft, reading the consent page that names the client and confirming specific choices. A person should continue only when they started that sign-in themselves.

## Sign-in, choices and one approved change

```mermaid
sequenceDiagram
    autonumber
    actor User
    participant Client as MCP client
    participant Worker as Connector Worker
    participant Entra as Microsoft Entra ID
    participant Resource as Graph or backend

    Note over Client,Worker: Connect
    Client->>Worker: Authorization request with PKCE for scope mcp
    Worker->>Entra: Sign-in for identity only
    Entra-->>Worker: Tenant and member identity
    Worker->>Worker: Check invitation and tenant policy
    Worker-->>User: Choices, all off
    User->>Worker: Confirm selected choices
    Worker->>Entra: Request only the selected delegated scopes
    Entra-->>Worker: Authorization code at the registered callback
    Worker->>Entra: Redeem code with a Workers OIDC assertion
    Entra-->>Worker: Delegated tokens
    Worker->>Worker: Encrypt and store the grant
    Worker-->>Client: Code, then an opaque MCP bearer

    Note over Client,Resource: Read
    Client->>Worker: Call a reviewed read
    Worker->>Worker: Check grant, right and arguments
    Worker->>Resource: Fixed request with the delegated token
    Resource-->>Worker: Result
    Worker-->>Client: Projected fields only

    Note over User,Resource: Change
    Client->>Worker: Propose one exact change
    Worker-->>Client: Review link
    User->>Worker: Sign in, inspect and approve once
    Worker->>Worker: Recheck target and access
    Worker->>Resource: Dispatch once
    Client->>Worker: Request the receipt
```

The steps under Change apply to the Productivity Connector. Scope Ferry forwards each authorized call with a fresh Worker assertion, and its backend verifies the Worker and the user independently. The [Scope Ferry guide](scope-ferry.md#verify-the-private-contract) shows that exchange.

## Three limits on access

```mermaid
flowchart LR
    Reviewed["Reviewed list in the registration"] --> Approved["Tenant or individual consent"]
    Approved --> Selected["Choices switched on for this connection"]
    Selected --> Exact["Exact approval for each change"]
```

| Limit | Set by | Effect |
| --- | --- | --- |
| Reviewed list | The build-time selection and the application registration | Bounds the scopes the software can ever request. There is no free-form scope option |
| Tenant approval | A tenant administrator, once for each client application | Approves the whole reviewed list for the organization. It switches nothing on |
| Individual consent | One member | Keeps Microsoft consent with that member when organization-wide approval is unwanted |
| Local choices | The user, for each connection | Start off. Only selected scopes are requested, and a broader returned token adds no rights |
| Exact approval | The user, for each proposed change | Covers one target and one set of arguments, once, within ten minutes |

Tenant approval and local choices are independent. Removing a local choice leaves tenant consent in place, and tenant consent never selects a choice for a user. The operator also lists the invited tenants and members in private policy. An approved organization can therefore still be limited to one invited member. See [setup](setup.md#choose-the-authorization-boundary), [individual consent](individual-consent.md) and [consent and approval](consent.md).

## Federation with Microsoft Entra ID

Each Worker has a Cloudflare [OIDC token binding](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/) with the audience `api://AzureADTokenExchange`. The application registration holds one [federated identity credential](https://learn.microsoft.com/en-us/graph/api/resources/federatedidentitycredential) pinned to the Cloudflare account issuer and the exact production Worker subject. At token exchange the Worker presents a fresh assertion where a confidential client would present a secret. Setup pins the production Worker subject, which excludes preview deployments.

The [setup script](../scripts/setup-entra.ts) creates the registration and the credential through a reviewed, digest-pinned plan. It never writes consent. The procedure is in [Enroll a closed deployment](setup.md).

## What these diagrams leave unproven

The diagrams describe the design in this repository. Tests run against synthetic identity providers and synthetic data. Live federation, tenant consent, client routing and backend ingress need verification in each installation. The [client](clients.md), [Scope Ferry](scope-ferry.md) and [security](../SECURITY.md) guides list the checks that remain pending.

The diagrams use Mermaid shapes and plain labels. No Microsoft or Azure icon files are included in this repository.
