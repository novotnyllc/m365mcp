# Connector for M365

Two pieces of software for connecting MCP clients to services that people sign in to with Microsoft Entra. Not affiliated with Microsoft.

**[Read the documentation](https://novotnyllc.github.io/m365mcp/)**

| | |
| --- | --- |
| **[The proxy](docs/proxy/index.md)** | Lets MCP clients use your own API that is protected by Entra. It handles MCP OAuth, Entra sign-in, the consent page and encrypted token storage. [Run the example](docs/proxy/example.md), then [put it in front of your API](docs/proxy/your-api.md) |
| **[Connector for M365](docs/m365/index.md)** | Lets MCP clients use Outlook, Teams, OneDrive, SharePoint and more through Microsoft Graph. Each person ticks what a client can do. [Set it up](docs/m365/index.md), then [connect a client](docs/clients/index.md) |

Both run on Cloudflare Workers in your own account. The Worker proves its identity to Entra through Cloudflare OIDC, so there is no client secret. Microsoft's tokens stay on the server.

**Writes take effect immediately.** The connector sends a change as soon as the client asks for it and has no approval step of its own. The MCP client must ask the person first. A connection can change only what the person turned on. See [permissions](docs/m365/permissions.md).

## Before you use it

- [Why it exists and where it fits](docs/why.md), with a dated comparison to Microsoft's current options
- [Security overview](docs/security/index.md) and [threat model](docs/security/threat-model.md). No independent human security audit has been done
- [Architecture](docs/reference/architecture.md)

## Develop

Use Node 26. The tests use synthetic data, and the builds run locally without deploying.

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
npm run test:example
npm run build:example
```

To preview the documentation, use Python 3.12 or later.

```sh
python3 -m venv .venv-docs
.venv-docs/bin/pip install --require-hashes -r requirements-docs.txt
.venv-docs/bin/zensical serve
```

[MIT license](LICENSE) · [Third-party notices](THIRD-PARTY-NOTICES.md) · [Report a vulnerability](SECURITY.md)
