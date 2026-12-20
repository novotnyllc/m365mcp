# Sign in and choose scopes

## Connect

1. Start sign-in from your MCP client. The browser goes to Microsoft first.
2. Sign in with your Microsoft work account. Only invited members of enrolled organizations can continue.
3. One page lists the available scopes, grouped by service such as Mail, Calendar and Files. Each shows its Microsoft name, for example `Mail.Read`, and scopes that allow changes carry a warning. Check that the page shows the expected service address, your account and your client.
4. Select the scopes you want and choose **Connect**. There is no further review page.
5. Return to the client and refresh its tool list.

Every scope starts off and each is selected on its own. Nothing is added for you, so you can connect with `Mail.Read` alone. The page also discloses the protocol scopes `openid`, `profile` and `offline_access`, which identify you and keep the connection signed in. They are separate from the Graph scopes and give no access to your data.

**Your selection is what the connector asks for. It is not an upper limit.** Microsoft can include [previously granted permissions](https://learn.microsoft.com/en-us/entra/architecture/authorize-applications-resources-workloads) in the same token, including write and send permissions you left unchecked. The connection can use every scope Microsoft returns, as long as your organization's policy lists it. Ask your client to call `microsoft365_discover` to see the scopes a connection really has. The page shows only scopes that your organization's policy allows, in English, Spanish or Japanese.

```mermaid
flowchart TD
    A["Start sign-in in the client"] --> B["Sign in with Microsoft"]
    B --> C{"Invited member"}
    C -->|no| D["Access denied"]
    C -->|yes| E["One page of scopes, all off at first"]
    E --> F{"Any scope selected"}
    F -->|no| D
    F -->|yes| G["Microsoft returns those scopes and any earlier grants"]
    G --> H["Connection ready"]
```

## What a scope allows

A scope is Microsoft's permission, and Microsoft defines what it covers. The connector does not narrow it.

- A `.Read` scope lets the client read that data whenever it asks, without a further prompt.
- A `.ReadWrite` scope also lets the client create, change and delete that data. `Files.ReadWrite` includes editing Excel workbooks and replacing or deleting files.
- A `.Send` scope lets the client send mail or post messages as you.

The connector sends a write to Microsoft as soon as the client requests it. Your MCP client decides whether to ask you first, so check how your client confirms actions before selecting a write scope. Choose the read form of a scope when reading is enough.

Your client and its model can see everything Graph returns for the scopes the connection has. Returned content, such as an email body, can contain misleading instructions. Treat it as untrusted.

## Change or remove access

Each connection is independent. Signing in again creates a new connection that requests the scopes you select then. It does not change or inherit from an earlier one.

To end a connection, revoke it from a client that supports revocation, or ask the operator to cut it off. Deleting a connection only in the client may leave it valid on the service. Removing a scope here leaves your organization's Microsoft consent in place.
