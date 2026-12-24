# Sign in and choose an access level

## Connect

1. Start sign-in from your MCP client. The browser goes to Microsoft first.
2. Sign in with your Microsoft work account. Only invited members of enrolled organizations can continue.
3. One page shows your account, the app and the address your browser will return to. Check all three. If someone sent you the link or you don’t recognize the return address, close the tab.
4. Choose an access level and select **Connect**. The browser goes to Microsoft once more, usually without a prompt.
5. Return to the client and refresh its tool list.

| Level | What the client can do |
| --- | --- |
| **Read-only** | Read and search the data you can access |
| **Standard** | Also create, edit and delete mail, events, files, contacts, tasks and notes, and draft email. Calendar changes can send invitations. Files and notebooks can be shared, including by public link where your organization allows it |
| **Elevated** | Also send email and Teams messages as you, change mailbox rules, and edit or delete documents and list items on SharePoint sites you can edit |

Read-only is selected at first every time. The page lists the exact Microsoft permissions of each level and shows only the levels your organization offers, in English, Spanish or Japanese.

```mermaid
flowchart TD
    A["Start sign-in in the client"] --> B["Sign in with Microsoft"]
    B --> C{"Invited member"}
    C -->|no| D["Access denied"]
    C -->|yes| E["One page of access levels"]
    E -->|Cancel| D
    E -->|Connect| F["Microsoft issues a token for that level"]
    F --> G["Connection ready"]
```

## What a level allows

Each level has its own Microsoft application. The connection’s token holds exactly that level’s permissions, so Microsoft enforces the limit.

The connector sends a write to Microsoft as soon as the client requests it. Your MCP client decides whether to ask you first, so check how it confirms actions before you choose Standard or Elevated.

Your client and its model can see everything Graph returns. Returned content, such as an email body, can contain misleading instructions. Treat it as untrusted. Read-only limits this connection to read requests and built-in searches. It does not stop a client from passing on what it has read.

## Change or remove access

Each connection is independent and keeps its level. To change level, connect again. The earlier connection stays active, so disconnect it first when you move to a lower level.

To end a connection, revoke it from a client that supports revocation, or ask the operator to cut it off. Deleting a connection only in the client may leave it valid on the service. A connection expires after 30 days without use, or after 90 days at most. Ending it does not undo sent messages, invitations, shared links or mailbox rules, and leaves your organization’s Microsoft consent in place.
