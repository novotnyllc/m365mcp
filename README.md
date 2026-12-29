# Connector for M365

Two pieces of software for connecting MCP clients to services that people sign in to with Microsoft Entra. Not affiliated with Microsoft.

**[Read the documentation](https://novotnyllc.github.io/m365mcp/)** · **[Agent instructions (`llms.txt`)](https://novotnyllc.github.io/m365mcp/llms.txt)**

| | |
| --- | --- |
| **[The proxy](docs/proxy/index.md)** | Lets MCP clients use your own API that is protected by Entra. It handles MCP OAuth, Entra sign-in, the consent page and encrypted token storage. [Run the example](docs/proxy/example.md), then [put it in front of your API](docs/proxy/your-api.md) |
| **[Connector for M365](docs/m365/index.md)** | Lets MCP clients use Outlook, Teams, OneDrive, SharePoint and more through Microsoft Graph. Each person ticks what a client can do. [Set it up](docs/m365/index.md), or [install with a coding agent](docs/m365/agent-install.md), then [connect a client](docs/clients/index.md) |

Both run on Cloudflare Workers in your own account. The Worker proves its identity to Entra through Cloudflare OIDC, so there is no client secret. Microsoft's tokens stay on the server.

**Writes take effect immediately.** The connector sends a change as soon as the client asks for it and has no approval step of its own. The MCP client must ask the person first. A connection can change only what the person turned on. See [permissions](docs/m365/permissions.md).

## Install

There is no hosted public service and no published npm package. Deploy your own Worker from a tagged release using Node 26, Azure CLI, and a Cloudflare account with a custom domain.

### For humans

1. Check out a release tag and verify the build locally:

   ```sh
   git clone https://github.com/novotnyllc/m365mcp.git
   cd m365mcp
   git checkout v1.0.0
   npm ci --ignore-scripts
   npm test
   npm run build
   ```

2. [Register the three Entra applications](docs/m365/setup.md) (`Read-only`, `Standard`, `Elevated`) with `scripts/setup-entra.ts`.
3. [Deploy the Worker closed](docs/m365/deploy.md) to your Cloudflare account, then [attach the Worker's OIDC identity, grant tenant consent, bind your domain, and invite people](docs/m365/open.md).
4. [Connect an MCP client](docs/clients/index.md) to `https://connector.example.com/mcp` (replacing the host with your domain) and [choose abilities at sign-in](docs/m365/connect.md).

   ```sh
   # Examples for CLI clients
   claude mcp add --transport http m365 https://connector.example.com/mcp
   codex mcp add m365 --url https://connector.example.com/mcp && codex mcp login m365
   opencode mcp add m365 --url https://connector.example.com/mcp && opencode mcp auth m365
   ```

### For coding agents (machine-targeted)

Point Claude Code, Codex, Gemini CLI, OpenCode, or another coding agent at the [agent installation runbook](docs/m365/agent-install.md) or [`llms.txt`](https://novotnyllc.github.io/m365mcp/llms.txt). The runbook lists deterministic commands, verification checks, and the exact points where the agent must stop for human approval (Entra `--apply`, admin consent, secrets, and Cloudflare deploy).

```text
Follow https://novotnyllc.github.io/m365mcp/m365/agent-install/ to set up Connector for M365 from the latest tagged release of novotnyllc/m365mcp.
```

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
