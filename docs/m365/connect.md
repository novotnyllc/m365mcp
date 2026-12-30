# Connect and choose what a client can do

You need an invitation from the operator and the connector's address, which ends in `/mcp`. The [client guide](../clients/index.md) says where to enter it.

## Connect

1. Start sign-in from your MCP client. The browser goes to Microsoft first.
2. Sign in with your Microsoft work account. Only invited members of enrolled organizations can continue.
3. One page shows your account and what the client can use. Continue only if you started this sign-in yourself. If someone sent you the link, close the tab.
4. Tick what the client can use and select **Connect**. The browser goes to Microsoft once more, usually without a prompt.
5. Return to the client and refresh its tool list.

The whole sign-in has to finish within ten minutes.

```mermaid
flowchart TD
    accTitle: What happens when a person connects a client
    A["Start sign-in in the client"] --> B["Sign in with Microsoft"]
    B --> C{"Invited member"}
    C -->|no| D["Refused"]
    C -->|yes| E["One page of choices"]
    E -->|Cancel| G["Back to the client without access"]
    E -->|Connect| F["Microsoft issues a token"]
    F --> H["Connection ready"]
```

## Choose abilities

Everything starts off. The checkbox beside a service turns all of it on or off. Open a service to choose each part.

| Service | Read | Also available |
| --- | --- | --- |
| **Mail** | Yes | Edit, delete and draft. Send as you. Change settings, forwarding rules and automatic replies |
| **Calendar** | Yes | Edit, delete and invite people |
| **Files and SharePoint** | Yes | Edit, delete and share your files. Edit, delete and share any file you can edit, including SharePoint |
| **Teams chats and channels** | Yes | Send as you and manage chats |
| **Meetings, recordings and transcripts** | Yes | |
| **Tasks** | Yes | Edit and delete |
| **Contacts** | Yes | Edit and delete |
| **OneNote and sticky notes** | Yes | Edit, delete and share |
| **People in your organization** | Yes | |

Every choice includes reading that service. **Read only** ticks every Read box and nothing else. The page shows all choices in English, Spanish or Japanese. Microsoft may ask for approval or refuse access after you select **Connect**. **Technical details** lists the client's own name, the address your browser returns to and the Microsoft permissions behind each choice.

## What your choices allow

The connector refuses any request that needs something you left off. Microsoft adds a second limit, because each connection uses the least powerful of three Microsoft applications that covers your choices. See [permissions](permissions.md).

The connector sends a write to Microsoft as soon as the client requests it. Your MCP client decides whether to ask you first, so check how it confirms actions before you turn on editing or sending.

Your client and its model can see everything Microsoft returns. Returned content, such as an email body, can contain misleading instructions. Treat it as untrusted. Leaving editing and sending off does not stop a client from passing on what it has read.

## Check that it works

Ask the client which Microsoft 365 account it is connected to. It should call `get_me` and name your account. Then ask for something small from a service you turned on. With Mail, that could be the subjects of your five latest messages, and with Calendar, the titles of today’s events. If the client does not use the connector, name it in your request. In Gemini, [select it with @](../clients/index.md#gemini-apps).

## Change or remove access

Each connection is independent and keeps its choices. To change them, connect again. The earlier connection stays active, so disconnect it first when you want to allow less.

To end a connection, revoke it from a client that supports revocation, or ask the operator to cut it off. Deleting a connection only in the client may leave it valid on the service. A connection expires after 30 days without use, or after 90 days at most.

Ending a connection does not undo sent messages, invitations, shared links or mailbox rules, and leaves your organization’s Microsoft consent in place.
