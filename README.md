# m365mcp

Connect a remote MCP client to Microsoft 365 with a work or school account. The client uses one HTTPS endpoint at `/mcp`. Microsoft Entra ID needs one Web callback for the deployment, regardless of how many clients connect.

- [Deploy Microsoft 365 on Azure](docs/deploying-m365mcp.md) covers registration, deployment, tenant onboarding, upgrades and incident response.
- [Use the standalone sidecar](docs/standalone-sidecar.md) explains how to put the proxy in front of another MCP server that accepts delegated Entra tokens.

## What gets access

Azure Container Apps exposes only the OAuth sidecar. After sign-in the user reviews the client, redirect and access preset. The client receives opaque tokens. The sidecar keeps delegated credentials encrypted in Cosmos DB and forwards an Entra access token to the selected upstream on each authorized request.

| Preset | MCP listener | Download listener | Tool policy |
| --- | --- | --- | --- |
| Read-Only | 127.0.0.1:3001 | 127.0.0.1:3101 | Upstream runs with `--read-only` |
| Full Access | 127.0.0.1:3000 | 127.0.0.1:3100 | Full organization tool set |

**Read-Only limits tools.** Both listeners use the same app registration. Its [69 delegated permissions](infra/m365-scopes.lock.json) combine both upstream reports. Read-Only itself requests `Files.ReadWrite` and `Tasks.ReadWrite`. Use a separate registration and deployment with a narrower backend for Graph-enforced isolation.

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

These checks run without a live tenant. Complete the [deployment checks](docs/deploying-m365mcp.md#verify-the-deployment) before admitting users.

## License

[MIT](LICENSE)
