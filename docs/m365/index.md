# Set up Microsoft 365

Follow these pages in order to connect your own organization. At the end, people you invite can connect an MCP client and choose what it can do. If you prefer to drive setup with a coding agent, use [Install with an agent](agent-install.md) or point the agent at [`llms.txt`](https://novotnyllc.github.io/m365mcp/llms.txt).

| Step | Page | Who does it |
| --- | --- | --- |
| 1 | [Register the Entra applications](setup.md) | Operator |
| 2 | [Deploy the Worker](deploy.md) with nobody invited | Operator |
| 3 | [Open it to people](open.md), which covers trust, consent, your domain and invitations | Operator and tenant administrator |
| 4 | [Connect a client and choose abilities](connect.md) | Each person |

Later, use [operations](operations.md) to change access, publish versions, rotate keys and respond to an incident. If something fails, start with [troubleshooting](troubleshooting.md).

## What you need

- **An Entra tenant** where you can register applications, and an administrator who can grant consent for the organization.
- **An Azure subscription in that tenant** and [Azure CLI](https://learn.microsoft.com/en-us/cli/azure/install-azure-cli). The setup script uses them to confirm which tenant and account it is working with. It creates no Azure resources.
- **A Cloudflare account** with a domain, for a Worker and a SQLite Durable Object.
- **Node 26** and a reviewed checkout of the [repository](https://github.com/novotnyllc/m365mcp).

Prepare the checkout from its root.

```sh
npm ci --ignore-scripts
npm test
```

The tests use synthetic data and need no account.

## Decide first

- **Which applications to approve in Microsoft.** Review [Read-only, Standard and Elevated](permissions.md#the-levels) with the tenant administrator. All three appear through the choices at sign-in. Writes run immediately.
- **Who runs it.** The operator can technically reach the access of every connected person. Read [the security overview](../security/index.md) together with the tenant administrator.
- **Whether you need it.** [Microsoft's own options](../why.md#microsofts-current-options) may cover your case with less work.
