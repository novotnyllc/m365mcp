# Example server on the proxy

A complete MCP server that uses [the proxy](../../docs/proxy/index.md) in front of its own small API, without Microsoft Graph. Use it to see how the proxy works and as the starting point for your own server.

| Directory | Role |
| --- | --- |
| [gateway](gateway) | An MCP server that uses the [proxy package](../../packages/broker) for sign-in, consent and token storage |
| [backend](backend) | A synthetic protected API that validates the person's token and the gateway's identity |

Follow the guide. The first page needs no tenant and no cloud account.

- [Start with the example](../../docs/proxy/example.md) has the commands to test, build and run both Workers on your machine.
- [Put it in front of your own API](../../docs/proxy/your-api.md) builds a server of your own, from Entra registration to deployment.
- [Your security duties](../../docs/proxy/security.md) lists what the proxy leaves to you.

All data is synthetic. Both Wrangler configurations are closed, with no public route, and no hosted copy exists. The template has never been deployed as it stands, so test your own deployment.
