# Scopes and warnings

The connector uses Microsoft Graph delegated permissions. It acts as the signed-in user and can reach only what that user can already reach. It requests no application permissions.

## The scope list

[packages/graph/src/scopes.ts](../packages/graph/src/scopes.ts) holds the complete list of Graph scopes the connector can request. The application registration lists the same scopes, and the [setup script](setup.md) checks that they match. The sign-in page offers the subset that tenant policy allows.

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

An administrator who wants a read-only deployment should leave write scopes out of the tenant policy. That list is the only limit the connector applies. A user's selection does not guarantee a read-only connection.

## Effective scopes

The connector requests the selected Graph scope names explicitly, with the protocol scopes, at authorization, at the code exchange and at each refresh. The Worker does not narrow what Microsoft returns. Only the setup script uses `https://graph.microsoft.com/.default`, in the one-time [admin consent link](setup.md#grant-consent).

Microsoft decides which scopes a token carries. A token can include [previously granted permissions](https://learn.microsoft.com/en-us/entra/architecture/authorize-applications-resources-workloads) for the same person and application, including write and send scopes that were left unchecked this time. Those scopes are usable on the connection.

The connector applies two checks to every token.

- Every requested scope is present.
- Every Graph scope in the token is in the tenant's configured list.

A token that fails either check is refused. `microsoft365_discover` reports the scopes the connection actually has, which can be more than the user selected.

A request that needs a scope the connection lacks reaches Graph and comes back as Graph's own error, normally status 403.

## Consent

Microsoft must have consent on record for each scope before it issues a token. Many of these scopes need an administrator. Tenant-wide admin consent for the whole registered list is the supported path, described in [setup](setup.md#grant-consent). Each person chooses which scopes the connector requests. Microsoft determines which scopes the returned token includes and may include earlier grants.

Keep invitations tightly limited. The tenant policy must cover all Graph scopes previously granted to this app, even for a test with only `Mail.Read` checked. If Microsoft includes a scope outside the policy, the broker refuses the token. Resolve unwanted grants in Entra before inviting members.

## Limits

- [Discovery](clients.md#discover) matches the HTTP method and path against delegated permissions. Its results do not restrict execution or guarantee access.
- Some Graph APIs need licenses, roles or policies that a scope alone does not provide.
- Beta endpoints can change without notice.
