# m365mcp

Connect a remote MCP client to Microsoft 365 with a work or school account. The client uses one HTTPS endpoint at `/mcp`. Microsoft Entra ID needs one Web callback for the deployment, regardless of how many clients connect.

- [Deploy Microsoft 365 on Azure](docs/deploying-m365mcp.md) covers registration, deployment, tenant onboarding, upgrades and incident response.
- [Use the standalone sidecar](docs/standalone-sidecar.md) explains how to put the proxy in front of another MCP server that accepts delegated Entra tokens.

## What gets access

Azure Container Apps exposes only the OAuth sidecar. After sign-in, check the account, client ID and return destination. Each connection starts with all areas off. Choose **Read** or **Read & write** for the areas this client needs. **Send mail** has a separate **None** or **Allow** choice.

For example, a client that drafts replies and checks availability needs **Mail and drafts** set to **Read & write** and **Calendars** set to **Read**. Leave **Send mail** and the other areas at **None**. Mail editing also allows moving and permanently deleting messages.

**All off**, **Read only** and **Full access** set the available choices together. Review **Across all areas** before approving. Its read tools include cross-service search and downloads. Its write tools include Graph batches that can use every permission in the Microsoft token.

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
