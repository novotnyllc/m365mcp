# Permissions

The connector uses Microsoft Graph delegated permissions. It acts as the signed-in user and can reach only what that user can already reach. It requests no application permissions.

## What a user can turn on

[abilities.ts](https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/abilities.ts) groups the permissions into the choices on the [sign-in page](connect.md#choose-abilities) and decides which choices each Graph request needs. The connector checks every request, every part of a batch and every download against them. A request that needs something left off returns `turned_off` and never reaches Graph.

The check reads the address, `$expand` and `$select`, and for some requests the body. When it does not recognize an address, it refuses the request unless the user turned everything on.

Microsoft's token can hold more than the user chose, because it covers a whole level. Anything finer than a level is enforced by the connector alone. The [threat model](../security/threat-model.md#c-01) describes what that means.

## The levels

The connector picks the lowest level that covers the user's choices. The user never sees the level. [scopes.ts](https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/scopes.ts) defines the exact permissions of each one.

| Level | Permissions | Adds |
| --- | --- | --- |
| Read-only | 40 | Every permission without `ReadWrite`, `Send` or `Create` in its name |
| Standard | 48 | `Mail.ReadWrite`, `Calendars.ReadWrite`, `Files.ReadWrite`, `Tasks.ReadWrite`, `Contacts.ReadWrite`, `Notes.ReadWrite`, `Notes.Create`, `ShortNotes.ReadWrite` |
| Elevated | 54 | `Mail.Send`, `ChatMessage.Send`, `ChannelMessage.Send`, `Chat.ReadWrite`, `MailboxSettings.ReadWrite`, `Sites.ReadWrite.All` |

Each level has its own Entra application registration with only those permissions and the protocol scopes `openid`, `profile` and `offline_access`.

Separate applications are what keep the levels apart. Consent in Entra is recorded for each application, and Microsoft says that a refresh token is [valid for every permission the client already has consent for](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow#refresh-the-access-token). With one shared application, the consent and refresh token behind a Read-only connection could also be used to get a token that writes. Microsoft documents that a request for `.default` [returns every permission already granted](https://learn.microsoft.com/en-us/entra/identity-platform/scopes-oidc#the-default-scope) for that application and API. The connector never requests `.default` when someone signs in.

The connector requests a level’s permissions by name and compares them with the `scope` field in Entra’s response. It does not read the access token itself, which Microsoft [tells clients to treat as opaque](https://learn.microsoft.com/en-us/entra/identity-platform/access-tokens). Entra can add the identity scope `email`, which gives no access to data. The same check applies at every renewal. One missing or one extra permission is refused, and at renewal it ends the connection. `microsoft365_discover` reports the user's choices and the permissions they include.

For the meaning of each permission, use Microsoft’s [permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference).

## Requests that change something need their own choice

Some Graph read permissions are enough for a change. Microsoft lists `Calendars.Read` for [forwarding an event](https://learn.microsoft.com/en-us/graph/api/event-forward?view=graph-rest-1.0) and `Tasks.Read` for [deleting a To Do list](https://learn.microsoft.com/en-us/graph/api/todotasklist-delete?view=graph-rest-1.0). The connector therefore treats every request other than GET as a change, apart from a short list that only reads, such as free/busy lookup, meeting-time suggestions, bulk presence and Microsoft Search. A change needs the matching choice.

A GET counts as reading, and Graph can still act on some of them. It can [set up a user’s OneDrive](https://learn.microsoft.com/en-us/graph/api/drive-get?view=graph-rest-1.0) in response to a GET.

## Subscription changes are blocked at every level

A Graph [subscription](https://learn.microsoft.com/en-us/graph/api/subscription-post-subscriptions?view=graph-rest-1.0) makes Microsoft report new mail or messages to an outside address without any further request, and read permissions allow it. The connector refuses requests that it recognizes as creating, changing or deleting one, directly or in a batch, whatever the user turned on. It recognizes them by a name in the address or in a JSON body, and Microsoft would allow them, so nothing else stands in the way. A spelling that the rule does not know would pass. How Microsoft treats unusual spellings is unknown. Deleting an existing subscription is refused too, so remove one with another tool or let it expire. See the [known limits](../security/threat-model.md#c-07).

Listing existing subscriptions at `/v1.0/subscriptions` changes nothing, so this rule does not refuse it. The connector does not assign that address to any service, so only a connection with everything turned on can read it.

The rule looks for a path segment that is the word `subscriptions`, in any letter case, or that starts with it followed by a space, a bracket, a plus or other punctuation. Changing a worksheet called "Subscriptions Q4" by name is therefore refused. So is changing a file called "Subscriptions 2026.xlsx" by name, except in a file path as described below. Use the ID of the item instead. A name passes when a letter, digit or underscore follows the word directly or after dots, hyphens or at signs, as in `subscriptions.txt` or `Subscriptions_2026`.

A file path directly after a drive, a drive item, a site or a share is left out when a colon closes it, as in `/me/drive/root:/Subscriptions%202026.xlsx:/content` or `/me/drive/root:/subscriptions/2026.xlsx:/content`. Without the closing colon, both are refused for a change. The rule also looks for a property with that name at any depth of a JSON body, and for links to a subscription. A list column or an extension with that name therefore cannot be written. The text of a message and the content of a file uploaded as text are not read.

## Writes act immediately

The connector sends writes directly to Graph without another approval step. A client can restrict an individual call to GET with `_meta["openai/readOnly"] = true`.

- **Excel.** Workbook requests run under `Files.ReadWrite`, which Microsoft describes as [creating, reading, updating and deleting the signed-in user’s files](https://learn.microsoft.com/en-us/graph/permissions-reference#filesreadwrite). It therefore also permits replacing and deleting them.
- **Mail.** `Mail.ReadWrite` permits deleting and moving messages and editing drafts. `Mail.Send` permits sending without a draft.
- **Sites.** `Sites.ReadWrite.All` permits editing and deleting documents and list items [in all site collections on the user’s behalf](https://learn.microsoft.com/en-us/graph/permissions-reference#sitesreadwriteall). It belongs to a separate choice, for any file the user can edit including SharePoint.
- **Permissions ending in `.All`** apply across the organization to whatever the user can reach.

A request can pass the connector's check and still lack a permission Graph wants. It comes back as Graph’s own error, normally status 403.

## Consent

Microsoft must have consent on record before it issues a token. Tenant-wide administrator consent for all three applications is the supported path, described in [setup](open.md#grant-consent).

If one person consents to an extra permission on one of the applications, their sign-ins at that level can fail. See [troubleshooting](troubleshooting.md#a-level-stops-working-for-one-person).

## Limits

- [Discovery](../clients/tools.md#discover) matches the HTTP method and path against delegated permissions. Its results do not guarantee access.
- Some Graph APIs need licenses, roles or policies that a permission alone does not provide.
- Beta endpoints can change without notice.
