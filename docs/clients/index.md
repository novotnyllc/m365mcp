# Connect a client

These steps apply to Connector for M365 and to any server built on [the proxy](../proxy/index.md). A client can connect when it meets all of these.

- It supports a remote server over Streamable HTTP, with a protocol version the server accepts. The connector accepts 2026-07-28, 2025-11-25 and 2025-06-18. Another server sets its own.
- It supports OAuth as a public client, which means without a client secret, and uses PKCE with S256.
- It identifies itself with a published metadata document or registers itself.

You need the server address. It is the installation's origin followed by `/mcp`, written here as `https://connector.example.com/mcp`. There is no client ID or secret to enter. Choose OAuth where the client asks.

## What the labels mean

| Label | Meaning |
| --- | --- |
| **Tested** | Someone used the connector in this client, and the page says what was seen and when |
| **Documented by its vendor** | The vendor describes adding a custom remote MCP server with OAuth. The connector was not tested there |
| **Untested** | Neither of the above |

Vendor instructions were checked in December 2026. Menus, plans and regions change often, so the linked page wins where it differs.

| Client | Label | How it registers, and conditions |
| --- | --- | --- |
| [Gemini Apps](#gemini-apps) | Tested | Dynamic registration. Worked only when named with `@` |
| [Gemini CLI](#gemini-cli) | Documented by its vendor | Dynamic registration |
| [Claude](#claude) | Documented by its vendor | Client metadata or dynamic registration |
| [Claude Code](#claude-code) | Documented by its vendor | Client metadata or dynamic registration |
| [ChatGPT](#chatgpt) | Documented by its vendor | Client metadata or dynamic registration |
| [Codex](#codex) | Documented by its vendor | Client metadata or dynamic registration |
| [VS Code with GitHub Copilot](#vs-code-with-github-copilot) | Documented by its vendor | Client metadata or dynamic registration |
| [Copilot Studio](#copilot-studio) | Documented by its vendor | Dynamic registration |
| [Microsoft 365 Copilot](#microsoft-365-copilot) | Documented by its vendor | Dynamic registration. Only through a declarative agent |
| [Mistral Vibe Work](#mistral-vibe-work) | Documented by its vendor | Dynamic registration |
| [Perplexity](#perplexity) | Documented by its vendor | Dynamic registration |
| [OpenCode](#opencode) | Documented by its vendor | Client metadata or dynamic registration |
| [Cursor](#cursor) | Documented by its vendor | Not stated in its guide |
| [Gemini Enterprise](#gemini-enterprise) | Documented by its vendor | Incompatible. It requires a client secret, and the proxy issues none |

The last column comes from the vendor pages linked in each section, read in December 2026. It describes what each vendor documents, and was not observed in a test, except for the Gemini condition.

After you add the server, sign in and approve what the client can do. With the connector you [choose abilities](../m365/connect.md). Before you allow editing or sending, check how the client confirms actions. The connector does not ask.

## Gemini Apps

**Tested.**

> [!IMPORTANT]
> In the maintainer's own use in December 2026, the connector worked in Gemini only when the prompt named it explicitly with `@`. Prompts that did not name it did not use it. This is an observation from one account.

Google's [page on custom apps](https://support.google.com/gemini/answer/17209137?hl=en) recommends entering `@` and selecting the app to make sure that Gemini uses it. The page does not call this mandatory.

Google offers custom apps to people aged 18 or over in the US, in English, with a personal Google Account and History turned on. Work and school Google accounts are excluded. The Microsoft account you connect is separate from this.

1. On a computer, open Gemini in a browser at `gemini.google.com` and go to **Settings**, then **Connected Apps**. It can be under **Personal Intelligence**.
2. Under **Custom apps**, enter the server address, or select **Add a custom app** first if you already have one.
3. Select **Next** and complete the sign-in.
4. In a prompt, type `@`, select the app and then ask. After setup on the web, the app also works in the mobile app.

Google says that Gemini currently asks for manual confirmation of every write action.

## Gemini CLI

**Documented by its vendor.** Add the server to `~/.gemini/settings.json`. The key is `httpUrl`, because `url` selects an older transport.

```json
{"mcpServers": {"m365": {"httpUrl": "https://connector.example.com/mcp"}}}
```

Start Gemini CLI and run `/mcp auth m365` if it does not open the browser by itself. Leave `trust` unset, because it turns off confirmation of tool calls. See [MCP servers in Gemini CLI](https://geminicli.com/docs/tools/mcp-server/).

## Claude

**Documented by its vendor** for the web, Claude Desktop and Cowork on all plans. Free accounts can have one custom connector.

1. Open the connectors page and select **Add**, then **Add custom connector**. On Team and Enterprise plans an owner does this under **Organization settings**, then **Connectors**, and members connect individually afterwards.
2. Enter the server address and select **Continue**.
3. Keep **OAuth** as the sign-in method. Choose Claude's own OAuth client or automatic registration. Do not choose your own OAuth client.
4. Select **Add**, then connect and sign in.
5. In a conversation, turn the connector on under **+**, then **Connectors**.

Claude connects from Anthropic's servers, also when you use the desktop app, so the address must be reachable from the internet. See [custom connectors](https://support.claude.com/en/articles/11175166-get-started-with-custom-connectors-using-remote-mcp).

## Claude Code

**Documented by its vendor.**

```sh
claude mcp add --transport http m365 https://connector.example.com/mcp
```

Start Claude Code, run `/mcp`, select the server and authenticate in the browser. See [MCP in Claude Code](https://code.claude.com/docs/en/mcp).

## ChatGPT

**Documented by its vendor** for ChatGPT on the web. OpenAI lists Business, Enterprise and Edu workspaces. On Business only admins and owners can add a server. On Enterprise and Edu an admin can allow others.

1. Open **Plugins**, select the plus button and then **Add custom MCP server**.
2. Enter a name and, under **Connection**, the server address.
3. Choose **OAuth**, acknowledge the warning and select **Create as a plugin**.
4. Review the tools, install the plugin and sign in.
5. Start a new conversation, type `@` and select the plugin.

Workspaces with the earlier interface use **Apps**, then **Create**. ChatGPT asks for confirmation of writes depending on the app's permissions and the action. See [custom MCP servers in ChatGPT](https://help.openai.com/en/articles/12584461-connecting-custom-mcp-servers-in-chatgpt) and the [developer guide](https://developers.openai.com/api/docs/guides/custom-mcp-server).

## Codex

**Documented by its vendor.**

```sh
codex mcp add m365 --url https://connector.example.com/mcp
codex mcp login m365
```

In the app or the IDE extension, add a **Streamable HTTP** server in the MCP settings, restart and select **Authenticate**. The setting `default_tools_approval_mode` controls when Codex asks before a tool call. See [MCP in Codex](https://developers.openai.com/codex/mcp).

## VS Code with GitHub Copilot

**Documented by its vendor.** Run **MCP: Add Server** from the Command Palette, choose **HTTP** and enter the server address and a name. Review the trust request, then sign in when asked. See [MCP servers in VS Code](https://code.visualstudio.com/docs/agent-customization/mcp-servers) and [how it handles OAuth](https://code.visualstudio.com/api/extension-guides/ai/mcp#authorization).

## Copilot Studio

**Documented by its vendor.** Your organization's data policies can block connectors.

1. On the agent's **Tools** page, select **Add a tool**, **New tool** and **Model Context Protocol**.
2. Enter a name, a description and the server address.
3. Choose **OAuth 2.0** and **Dynamic discovery**, then **Create**.
4. Select **Next**, create a connection, sign in and add the server to the agent.

See [connecting an existing MCP server](https://learn.microsoft.com/en-us/microsoft-copilot-studio/mcp-add-existing-server-to-agent).

## Microsoft 365 Copilot

**Documented by its vendor** for a declarative agent that a developer builds and an administrator can deploy. Use Microsoft 365 Agents Toolkit in Visual Studio Code, create a declarative agent, add an action that starts with an MCP server and choose OAuth with dynamic registration. See [building a plugin from an MCP server](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/build-mcp-plugins).

## Mistral Vibe Work

**Documented by its vendor.** Le Chat [is now called Vibe](https://help.mistral.ai/en/articles/682992-le-chat-is-now-vibe). An administrator adds custom servers. On Free, Pro and Max plans that is the account owner. Open **Connectors**, select **Add Connector** and **Custom MCP Connector**, enter a name without spaces and the server address, select **Connect** and sign in. See [MCP connectors](https://docs.mistral.ai/vibe/work/web/connectors/mcp-connectors).

## Perplexity

**Documented by its vendor.** Open **Plugins**, then **Add custom** and **Add MCP connector**, and select **Remote**. Enter a name and the server address. Under **Advanced**, choose **OAuth** and **Streamable HTTP**. Add it and select **Connect**. In an organization, an administrator must allow members to add connectors. See [custom remote connectors](https://www.perplexity.ai/help-center/en/articles/13915507-adding-custom-remote-connectors).

## OpenCode

**Documented by its vendor.**

```sh
opencode mcp add m365 --url https://connector.example.com/mcp
opencode mcp auth m365
```

See [MCP servers in OpenCode](https://opencode.ai/docs/mcp-servers/).

## Cursor

**Documented by its vendor.** Add the server to `~/.cursor/mcp.json`, or to `.cursor/mcp.json` in a project, and sign in when asked.

```json
{"mcpServers": {"m365": {"url": "https://connector.example.com/mcp"}}}
```

See [Cursor's MCP guide](https://cursor.com/guides/coding-agent-mcp).

## Gemini Enterprise

**Documented by its vendor, and incompatible with the proxy.** Google's guide for a [custom MCP server](https://docs.cloud.google.com/gemini-enterprise/client/enterprise/admin/custom-mcp-server) requires a client secret and says that clients with PKCE and no secret are not supported. The proxy issues no client secrets.

## Another client

Check that it accepts a remote server address and OAuth, and that it can register itself. The proxy publishes what it supports at `/.well-known/oauth-authorization-server`. If a sign-in is refused, see [troubleshooting](../proxy/troubleshooting.md#sign-in-pages). [Architecture](../reference/architecture.md#clients) describes the rules for clients.
