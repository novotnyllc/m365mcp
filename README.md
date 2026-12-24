# Connector for M365

Use Outlook, Teams, OneDrive and more from an MCP client. Not affiliated with Microsoft.

Connect an MCP client to Microsoft Graph through a Cloudflare Worker. At sign-in, each person chooses from the delegated scopes their organization allows. All scopes start off. The Worker keeps Microsoft tokens out of the model and uses Cloudflare OIDC to authenticate to Entra.

**Writes take effect immediately.** The MCP client must ask for confirmation before sending a write. The connector has no separate approval step. Microsoft can also include permissions that were granted earlier, including write and send permissions that were left unchecked, and the connection can use them. See [scopes and warnings](docs/permissions.md#effective-scopes).

## Use the connector

- `get_me` identifies the connected account.
- [Everyday lookups](docs/clients.md#everyday-lookups) such as `search_outlook_email`, `search_teams_messages` and `list_planner_tasks` read one service each. A connection lists only those its scopes allow.
- `microsoft365_discover` lists the scopes Microsoft granted and filters [endpoint suggestions](docs/clients.md#discover) by those scopes.
- `microsoft365_execute` sends one Graph request and returns the status, selected headers and response body. Files and large results come back as [single-use download links](docs/clients.md#files-and-large-results).

For example, to list the five most recent messages, use `search_outlook_email` with a limit of 5, or `microsoft365_execute` with a mail read scope.

```json
{"path": "/v1.0/me/messages", "query": {"$top": 5, "$orderby": "receivedDateTime desc", "$select": "subject,from,receivedDateTime"}}
```

[Connect a client](docs/clients.md) · [Choose scopes](docs/consent.md) · [Review permissions](docs/permissions.md)

## Install and develop

[Set up Entra](docs/setup.md), [deploy the Worker](docs/deploy.md) and [operate the connector](docs/operations.md). See the [architecture](docs/architecture.md) and [security model](docs/security.md) before granting access.

Use Node 26. The tests use synthetic data and the build runs locally without deploying.

```sh
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
```

To reuse the broker with another API, see the optional [Entra MCP example](examples/entra-mcp/README.md).

[MIT license](LICENSE) · [Third-party notices](THIRD-PARTY-NOTICES.md) · [Report a vulnerability](SECURITY.md)
