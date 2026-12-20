# Scopes and warnings

The connector uses Microsoft Graph delegated permissions. It acts as the signed-in user and can reach only what that user can already reach. It requests no application permissions.

## The scope list

[packages/graph/src/catalog.ts](../packages/graph/src/catalog.ts) holds the complete list of Graph scopes the connector can request. The application registration lists the same scopes, and the [setup script](setup.md) checks that they match. The sign-in page offers the subset that tenant policy allows.

The list covers mail, calendar, contacts and people, files, OneNote, tasks, Teams and chat, online meetings, sites and user profiles. Read the file for the exact names. For the meaning of each scope, use Microsoft's [permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference).

Sign-in also requests the protocol scopes `openid`, `profile` and `offline_access` for identity and renewal. They are disclosed on the sign-in page, are separate from the selectable Graph scopes and give no access to Microsoft 365 data.

No Graph scope is required or implied. Each one is selected on its own, including `User.Read`.

## Write scopes act immediately

The connector sends writes directly to Graph without another approval step. A client can restrict an individual call to GET with `_meta["openai/readOnly"] = true`. That flag leaves the connection's scopes unchanged.

| Scope pattern | What Microsoft permits |
| --- | --- |
| `*.Read`, `*.ReadBasic`, `*.Read.All`, `*.Read.Shared` | Reading |
| `*.ReadWrite`, `*.ReadWrite.All` | Reading, creating, changing and deleting |
| `Mail.Send`, `ChatMessage.Send`, `ChannelMessage.Send` | Sending as the user |
| `Notes.Create` | Creating OneNote content |

Points that are easy to miss.

- **Excel.** Workbook requests run under `Files.ReadWrite`. That scope permits changing cells, tables and sheets, and it also permits replacing and deleting any file the user can edit. No narrower Graph scope exists for workbook reads through a session that also blocks writes.
- **Mail.** `Mail.ReadWrite` permits deleting and moving messages and editing drafts. `Mail.Send` permits sending without a draft.
- **Sites.** `Sites.ReadWrite.All` covers every site the user can edit.
- **Scopes ending in `.All`** apply across the organization to whatever the user can reach.

An administrator who wants a read-only deployment should leave write scopes out of the tenant policy. A user who wants a read-only connection should select only read scopes.

## Exact scopes

A connection holds exactly the scopes selected at sign-in. The connector asks Microsoft for those scopes and refuses a response that has fewer, more or duplicated Graph scopes. `microsoft365_discover` reports the scopes the connection holds.

A request that needs a scope the connection lacks reaches Graph and comes back as Graph's own error, normally status 403. A connection's scopes are fixed. For a different set, the user creates a connection with those scopes.

## Consent

Microsoft must have consent on record for each scope before it issues a token. Many of these scopes need an administrator. Tenant-wide admin consent for the whole registered list is the supported path, described in [setup](setup.md#grant-consent). Admin consent does not select any scope for a user. Each person still chooses scopes for each connection, within tenant policy.

## Limits

- The endpoint hints from `microsoft365_discover` are suggestions. They do not restrict what a request can reach, and they do not cover all of Graph.
- Some Graph APIs need licenses, roles or policies that a scope alone does not provide.
- Beta endpoints can change without notice.
