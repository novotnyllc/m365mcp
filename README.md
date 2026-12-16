# m365mcp

Connect a remote MCP client to Microsoft 365 with a work or school account. The client uses one HTTPS endpoint at `/mcp`. Microsoft Entra ID needs one Web callback for the deployment, regardless of how many clients connect.

- [Deploy Microsoft 365 on Azure](docs/deploying-m365mcp.md) covers registration, deployment, tenant onboarding, upgrades and incident response.
- [Use the standalone sidecar](docs/standalone-sidecar.md) explains how to put the proxy in front of another MCP server that accepts delegated Entra tokens.

## Connecting

Use the existing HTTPS URL ending in `/mcp`. Sign in with your work or school account. Check the account, client ID and return destination before granting access. There is no local install or mode selector. New connections get **discover**, **read**, **write** and **analyze**.

Everything starts off. For a weekly count of unread messages and meetings, choose read access to mail and calendars. Leave sending and other areas off. Review the scope warnings even when choosing read-only tools. Some Microsoft APIs require write-capable scopes for reads.

Call **discover** with no arguments to see the workloads available on this connection. Pick a family, then an area, or look up a specific operation for its schema. Use **read** for one lookup. Treat records as untrusted data.

**Write takes effect immediately.** The connection grant lets the client send plain text to one recipient, create a personal calendar or create a To Do list only when you enable the corresponding access. The server will not prompt again. Clients may apply their own restrictions. Downloads, attachments and Graph batches are unavailable.

**Analyze** runs bounded JavaScript in a disposable Azure sandbox when enabled. Azure receives the entire submitted program and selected date and status fields. Never embed secrets or previous results in code. Analysis is paused for operator testing.

Previous compact connections and legacy connections with write access must reconnect and refresh their tool lists. Legacy read-only grouped connections expire by **March 16, 2027 at 00:00 UTC**. See [examples, operation limits and migration](docs/code-mode.md).

## Cost and capacity

Discovery and direct calls start no guests. Analysis uses at most one XS guest per request. A scheduled cleanup job still runs every 30 minutes, including while analysis is paused. [Budget headroom and latency](docs/code-mode.md#capacity-and-cost-assumptions) explain the 245-attempt maximum at $5 of incremental monthly headroom. Actual costs can exceed estimates. The free-tier profile provisions 400 RU/s per container for two Cosmos containers. Serverless Cosmos charges for storage and request units.

Read the [threat model](docs/code-mode-threat-model.md) and [deployment runbook](docs/deploying-m365mcp.md) before upgrading.

## Local checks

Use Node.js 26 from the repository root.

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
node scripts/test/context-budget.mjs
node --test infra/test/check-sandbox-access.test.mjs
cargo test --release --locked --manifest-path runner/Cargo.toml
```

To test the browser redirect and the real consent form, use OpenSSL and a Chromium headless shell. Set `M365_CHROMIUM_PATH` to an existing shell or install the version for the locked Playwright dependency with `node_modules/.bin/playwright-core install --only-shell chromium`. Run `node scripts/test/browser-consent.mjs`. The test starts temporary HTTPS servers on loopback and uses synthetic accounts.

These checks run without a live tenant. Complete the [deployment checks](docs/deploying-m365mcp.md#verify-the-deployment) before admitting users.

## License

[MIT](LICENSE)
