# m365mcp

Connect a remote MCP client to Microsoft 365 with a work or school account. The client uses one HTTPS endpoint at `/mcp`. Microsoft Entra ID needs one Web callback for the deployment, regardless of how many clients connect.

- [Deploy Microsoft 365 on Azure](docs/deploying-m365mcp.md) covers registration, deployment, tenant onboarding, upgrades and incident response.
- [Use the standalone sidecar](docs/standalone-sidecar.md) explains how to put the proxy in front of another MCP server that accepts delegated Entra tokens.

## What gets access

Azure Container Apps exposes only the OAuth sidecar. After sign-in, check the account, client ID and return destination. Expand any of the eight sections to review the 32 permission choices. Everything starts off.

For example, to draft replies and check availability, set **Mail and drafts** to **Read & write** and **Calendars** to **Read**. Leave everything else at **None**, including both sending options. Mail editing also allows moving and permanently deleting messages.

The global **Read only** and **Read & write** shortcuts set the standard choices and clear cross-service access. **All off** clears everything. To use cross-service search or downloads, open **Search, downloads and batch requests** and opt in separately. Its write level also enables Graph batches that can use every permission in the Microsoft token.

The client receives opaque tokens. The sidecar keeps the delegated credentials encrypted in Cosmos DB, filters the tool list and checks each invocation against the [approved tools](infra/m365-permissions.json) for that connection. Read-only selections also use a separate read-only listener. Entra can include previously consented permissions in the underlying token. See [what the limits cover](docs/deploying-m365mcp.md#how-permission-groups-work).

**Upgrading an existing deployment?** Deploy the updated template with the matching sidecar image. The image alone leaves the previous preset configuration in place. [Plan for users to reconnect](docs/deploying-m365mcp.md#upgrade-or-roll-back).

## Cost and capacity

| Workload | What to budget for |
| --- | --- |
| Idle or occasional | Consumption scales to zero. An eligible Cosmos free-tier account with 400 RU/s can keep idle cost near zero within allowances. Expect cold starts. |
| Intermittent without free tier | Serverless Cosmos charges for consumed request units and storage. Include active compute, requests and network traffic. |
| Sustained or bursty | Measure throttling, memory, latency and egress. The template caps replicas at one and free-tier throughput at 1,000 RU/s. Revisit capacity and session consistency before scaling out. |

Allow for DNS, monitoring and costs beyond subscription grants. Budget notifications do not stop spending.

## Local checks

Use Node.js 26 from the repository root.

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
```

To test the browser redirect and the real consent form, use OpenSSL and a Chromium headless shell. Set `M365_CHROMIUM_PATH` to an existing shell or install the version for the locked Playwright dependency with `node_modules/.bin/playwright-core install --only-shell chromium`. Run `node scripts/test/browser-consent.mjs`. The test starts temporary HTTPS servers on loopback and uses synthetic accounts.

These checks run without a live tenant. Complete the [deployment checks](docs/deploying-m365mcp.md#verify-the-deployment) before admitting users.

## License

[MIT](LICENSE)
