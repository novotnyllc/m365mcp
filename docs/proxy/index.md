# Why the proxy exists

You have an API protected by Microsoft Entra, and you want people to use it from MCP clients such as Claude, ChatGPT or Codex. The proxy handles the sign-in between the two. You write the part that knows your API.

If this is all you came for, run [the example](example.md), then [put the proxy in front of your own API](your-api.md) and learn how to [operate it](operate.md). You need nothing from the Microsoft 365 section.

The proxy is the package `packages/broker` in this repository, and the code and some settings call it the broker. [Connector for M365](../m365/index.md) is one server built on it. The [example](example.md) is a second one, in front of a different API and without Microsoft Graph.

## The problem

MCP clients and Entra make different assumptions about how an app becomes known.

| Question | An MCP client | Entra |
| --- | --- | --- |
| **Who the client is** | Expects to connect to a server it has never seen. The MCP specification lets it [identify itself][mcp-registration] with a metadata document at its own address, or register by itself | Expects an application registration made in advance. It [does not support dynamic registration][entra-dcr]. Support for metadata documents is in [public preview][entra-cimd], which Microsoft does not recommend for production |
| **Where the browser returns** | Uses its vendor's address, a loopback address with a port chosen at start, or an app address | Accepts [addresses registered on the application][entra-redirect] |
| **Which token it holds** | Sends the server a token issued for that server | Issues tokens for the API a client asks for |

The third row leads to a shortcut that causes real harm. A server could take a Microsoft token from the client and send it on to the API. MCP calls this [token passthrough][mcp-passthrough] and forbids it. The server cannot tell who the token was meant for, the client holds a credential that works directly against your API, and the logs cannot show which client or server made a call.

## What the proxy does

To the MCP client, the proxy is the OAuth authorization server. To Entra, it is a confidential client with a separate application registration for each access level.

```mermaid
sequenceDiagram
    accTitle: Sign-in and one call through the proxy
    participant Client as MCP client
    participant Proxy
    participant Entra as Microsoft Entra ID
    participant Api as Your API
    Client->>Proxy: Register or point to metadata, then authorize with PKCE
    Proxy->>Entra: Sign the person in
    Entra-->>Proxy: Verified identity
    Proxy->>Proxy: Check the invitation and show the consent page
    Proxy->>Entra: Request the chosen level's permissions
    Entra-->>Proxy: Microsoft tokens, stored encrypted
    Proxy-->>Client: The proxy's own tokens
    Client->>Proxy: MCP request with the proxy's token
    Proxy->>Api: Your handler calls the API with the Microsoft token
    Api-->>Client: The result, through your handler
```

- **Clients need no registration by you.** It accepts metadata documents and dynamic registration from public clients that use PKCE with S256. Each return address must match exactly, except that an HTTP loopback address may use any port.
- **The person approves every client.** Each sign-in shows a consent page. No earlier approval carries over to a new client.
- **Microsoft's tokens stay on the server.** The client gets random tokens that work only with your server. Refresh tokens change at each use, and a repeated one ends the connection.
- **Only invited people get in.** A policy lists tenants, members and permissions. Removing someone ends their connections once the [new policy is active](operate.md#confirm-that-a-change-is-active).
- **Permissions match the level.** Each access level has its own Entra application. The proxy requests that level's permissions and compares them with the `scope` field in Entra's response. One more or one fewer is refused. A level can hold more than the person picked, and your handler enforces anything finer.
- **There is no client secret to store or rotate.** The Worker proves its identity to Entra with a short-lived token from Cloudflare.

## What you still own

The proxy decides who is connected and with which permissions. It does not know what a request to your API means. You own these parts.

- The request handler, including any choice finer than a level.
- Your API, which must validate the token it receives.
- The Entra applications, the Worker, its keys and its policy.

[Your security duties](security.md) covers them in detail.

## When you may not need it

- **Your clients can register with Entra.** If you control the clients, or they accept a client ID you give them, your MCP server can use Entra directly. Microsoft documents [how to secure an MCP server with Entra][entra-mcp].
- **The clients you need work with Entra's preview.** Microsoft lists [which clients it has tested][entra-cimd]. In December 2026 that list included Claude, Claude Code and Codex, and marked ChatGPT and Visual Studio Code as not supported. If your clients are on it and a preview is acceptable, this removes much of the need for a proxy.
- **You do not run on Cloudflare.** The proxy depends on Workers, Durable Objects and Cloudflare's Worker identity.
- **You need roles, groups or an outside identity provider.** Invitations are a list of people in the policy. Other providers are not supported.

This comparison was checked in December 2026 and will age, because Entra's support for MCP clients is changing.

## How it is packaged

`@m365mcp/broker` is a private workspace package. It is not published to npm and makes no promise of a stable interface. To use it, fork or copy this repository and build your server inside the workspace, as the [example](example.md) does. Follow `main` for security fixes.

It has one runtime dependency, [`jose`](https://github.com/panva/jose), for signed tokens.

[mcp-registration]: https://modelcontextprotocol.io/specification/2026-07-28/basic/authorization/client-registration
[mcp-passthrough]: https://modelcontextprotocol.io/docs/2026-07-28/tutorials/security/security_best_practices#token-passthrough
[entra-dcr]: https://learn.microsoft.com/en-us/azure/app-service/configure-authentication-mcp
[entra-cimd]: https://learn.microsoft.com/en-us/entra/agent-id/client-id-metadata-documents
[entra-redirect]: https://learn.microsoft.com/en-us/entra/identity-platform/reply-url
[entra-mcp]: https://learn.microsoft.com/en-us/entra/agent-id/secure-mcp-server-with-entra-id
