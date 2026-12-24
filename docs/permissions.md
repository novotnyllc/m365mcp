# Permissions

The connector uses Microsoft Graph delegated permissions. It acts as the signed-in user and can reach only what that user can already reach. It requests no application permissions.

## What a user can turn on

[packages/graph/src/abilities.ts](../packages/graph/src/abilities.ts) groups the permissions into the choices on the [sign-in page](consent.md) and decides which choices each Graph request needs. The connector checks every request, every part of a batch and every download against them. A request that needs something left off returns `turned_off` and never reaches Graph.

The check reads the address, `$expand` and `$select`, and for some requests the body. When an address is not one it recognizes, it refuses the request unless the user turned everything on.

Microsoft's token can hold more than the user chose, because it covers a whole level. Anything finer than a level is enforced by the connector alone.

## The levels

The connector picks the lowest level that covers the user's choices. The user never sees the level.

[packages/graph/src/scopes.ts](../packages/graph/src/scopes.ts) defines the exact permissions of each level.

| Level | Permissions | Adds |
| --- | --- | --- |
| Read-only | 40 | Every permission without `ReadWrite`, `Send` or `Create` in its name |
| Standard | 48 | `Mail.ReadWrite`, `Calendars.ReadWrite`, `Files.ReadWrite`, `Tasks.ReadWrite`, `Contacts.ReadWrite`, `Notes.ReadWrite`, `Notes.Create`, `ShortNotes.ReadWrite` |
| Elevated | 54 | `Mail.Send`, `ChatMessage.Send`, `ChannelMessage.Send`, `Chat.ReadWrite`, `MailboxSettings.ReadWrite`, `Sites.ReadWrite.All` |

Each level has its own Entra application registration with only those permissions and the protocol scopes `openid`, `profile` and `offline_access`. Microsoft can return every permission an application was ever granted, whatever one sign-in requests, so separate applications are what keep the levels apart.

The connector requests a level’s permissions by name and accepts only a token that holds exactly those Graph permissions. Entra can add the identity scope `email`, which gives no access to data. The same check applies at every renewal. A token with one missing or one extra permission is refused, and at renewal it ends the connection. `microsoft365_discover` reports the user's choices and the permissions they include.

For the meaning of each permission, use Microsoft’s [permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference).

## Reading never includes changes

Some Graph read permissions allow changes. `Calendars.Read` allows [forwarding an invitation](https://learn.microsoft.com/en-us/graph/api/event-forward?view=graph-rest-1.0) and `Tasks.Read` allows [deleting a To Do list](https://learn.microsoft.com/en-us/graph/api/todotasklist-delete?view=graph-rest-1.0). The connector therefore treats every request other than GET as a change, apart from a short list that only reads, such as free/busy lookup, meeting-time suggestions, bulk presence and Microsoft Search. A change needs the matching choice.

Graph can still act on some reads. It can [set up a user’s OneDrive](https://learn.microsoft.com/en-us/graph/api/drive-get?view=graph-rest-1.0) in response to a GET.

## Subscriptions are blocked at every level

A Graph [subscription](https://learn.microsoft.com/en-us/graph/api/subscription-post-subscriptions?view=graph-rest-1.0) makes Microsoft send new mail or messages to an outside address without any further request, and read permissions allow it. The connector refuses to create, change or delete one, directly or in a batch. Reading existing subscriptions works. The rule covers every path with a segment named `subscriptions`, so change a list, worksheet or folder with that exact name by its ID.

## Writes act immediately

The connector sends writes directly to Graph without another approval step. A client can restrict an individual call to GET with `_meta["openai/readOnly"] = true`.

- **Excel.** Workbook requests run under `Files.ReadWrite`, which also permits replacing and deleting any file the user can edit.
- **Mail.** `Mail.ReadWrite` permits deleting and moving messages and editing drafts. `Mail.Send` permits sending without a draft.
- **Sites.** `Sites.ReadWrite.All` covers every site the user can edit. `Files.ReadWrite` covers some files in sites too.
- **Permissions ending in `.All`** apply across the organization to whatever the user can reach.

A request can pass the connector's check and still lack a permission Graph wants. It comes back as Graph’s own error, normally status 403.

## Consent

Microsoft must have consent on record before it issues a token. Tenant-wide administrator consent for all three applications is the supported path, described in [setup](setup.md#grant-consent).

If one person consents to an extra permission on one of the applications, their sign-ins at that level fail. See [operations](operations.md#a-level-stops-working-for-one-person).

## Limits

- [Discovery](clients.md#discover) matches the HTTP method and path against delegated permissions. Its results do not guarantee access.
- Some Graph APIs need licenses, roles or policies that a permission alone does not provide.
- Beta endpoints can change without notice.
