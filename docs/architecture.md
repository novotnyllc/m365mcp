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

The application registration has no password or certificate, and the repository contains no credential. The MCP client is a public client. The connector accepts one reviewed client identifier with PKCE and a loopback callback. Dynamic client registration is disabled. Details are in [client qualification](clients.md).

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
