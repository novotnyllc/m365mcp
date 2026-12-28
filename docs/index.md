# Connector for M365 { #home }

This repository holds two pieces of software for connecting MCP clients, such as chat and coding tools, to services that people sign in to with Microsoft Entra. Each is useful on its own. Not affiliated with Microsoft.

## The proxy

An OAuth server and token store that stands between MCP clients and an API protected by Entra. It lets clients you have never registered sign people in, without giving them a Microsoft token. It is for developers who want MCP clients to use their own API, and it does not need the connector. You supply the API, its Entra applications and the code that handles each request.

[Why the proxy exists](proxy/index.md) · [Run the example](proxy/example.md) · [Use your own API](proxy/your-api.md) · [Operate it](proxy/operate.md)

## Connector for M365

An MCP server for Outlook, Teams, OneDrive, SharePoint and more, built on the proxy. It is for people who want MCP clients to use their own Microsoft 365 organization. Each person ticks what a client can do. You supply three Entra applications and a Cloudflare account.

[Set up Microsoft 365](m365/index.md) · [Connect a client](clients/index.md) · [Troubleshooting](m365/troubleshooting.md)

## How they fit together

Both run on Cloudflare Workers in an account you control. Neither needs a client secret, because the Worker proves its identity to Entra with a short-lived token from Cloudflare.

```mermaid
flowchart TB
    accTitle: The proxy and the connector between MCP clients, Entra and APIs
    client["MCP client"] -->|"proxy token"| proxy["The proxy"]
    proxy <-->|"sign-in"| entra["Microsoft Entra ID"]
    proxy --> connector["Connector for M365"]
    proxy --> handler["Your request handler"]
    connector -->|"delegated token"| msgraph["Microsoft Graph"]
    handler -->|"delegated token"| api["Your API"]
```

## Before you decide

- **Deciding whether you need this.** [Why it exists and where it fits](why.md) compares it with what Microsoft offers today and says when to use that instead.
- **Reviewing the security.** The [threat model](security/threat-model.md) documents threats, controls, the available test evidence, gaps and remaining risks. The [security overview](security/index.md) is the short version.
- **Setting up a client.** The [client guide](clients/index.md) has steps for Gemini, Claude, ChatGPT, Codex, VS Code and others.

## Before you rely on it

- **Writes take effect immediately.** The connector sends a change as soon as the client asks for it. The client is the only place a person can be asked to confirm.
- **You run it.** There is no public service. An installation serves the people its operator invites, and that operator can technically reach every connected person's access.
- **No independent human security audit has been done.** The [threat model](security/threat-model.md#limits-of-this-document) lists what was not examined.
