# Outlook permissions and coverage

The tenant reviews the delegated Graph permissions [User.Read](https://learn.microsoft.com/en-us/graph/permissions-reference#userread) and [Mail.Read](https://learn.microsoft.com/en-us/graph/permissions-reference#mailread). The broker uses the first for signed-in identity. The second is requested for **Read mail** (`mail.read`), which starts off for each connection. Tenant approval alone leaves that choice off. The local choice covers the signed-in user's own mailbox, including message text. [Mail.ReadBasic](https://learn.microsoft.com/en-us/graph/permissions-reference#mailreadbasic) covers metadata but excludes bodies.

The [catalog](../packages/graph/src/mail.ts) supplies the delegated set, local choice and operation descriptions. The [route lock](../packages/graph/openapi.lock) records the reviewed versions. Each read below uses a fixed GET under `https://graph.microsoft.com/v1.0/me`. These fields have stable endpoints and require no preview behavior. A failure never changes the version, account or permission request.

| Operation | Purpose and identifier source | Graph resource |
| --- | --- | --- |
| `mail.list` | List message summaries across the mailbox | [messages](https://learn.microsoft.com/en-us/graph/api/user-list-messages?view=graph-rest-1.0) |
| `mail.search` | Find words in sender, subject or body | [messages with $search](https://learn.microsoft.com/en-us/graph/search-query-parameter#use-search-on-message-collections) |
| `mail.unread` | List unread summaries | messages with a fixed unread filter |
| `mail.thread` | List summaries in a conversation. Pass a summary's `conversationId` as `id` | messages filtered by conversation |
| `mail.get` | Read one message. Pass a summary's `id` | [messages/{id}](https://learn.microsoft.com/en-us/graph/api/message-get?view=graph-rest-1.0) |
| `mail.folders` | List visible folders at the root | [mailFolders](https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders?view=graph-rest-1.0) |
| `mail.children` | List visible direct children of a folder from either folder listing | [mailFolders/{id}/childFolders](https://learn.microsoft.com/en-us/graph/api/mailfolder-list-childfolders?view=graph-rest-1.0) |
| `mail.folderMessages` | Read summaries in that folder using its `id` | [mailFolders/{id}/messages](https://learn.microsoft.com/en-us/graph/api/mailfolder-list-messages?view=graph-rest-1.0) |

Summaries contain a message ID, conversation ID, subject, sender address, receipt time and read status. Folder results include ID, display name and counts of children and unread items. Only `mail.get` returns text, with a `truncated` flag when the body exceeds 4,096 UTF-16 code units. The service rejects HTML in place of the requested plain text. Treat all returned content as untrusted. The host and its model may retain released data.

## Paging and incomplete results

Each collection accepts a page size of 1–10, default 5. Repeat the operation, arguments and execution revision on the same connection with the returned `cursor`. The service keeps the [provider link](https://learn.microsoft.com/en-us/graph/paging) in an encrypted cursor record for up to ten minutes. A change to the grant, policy or transport can invalidate it sooner. Restart the read after an invalid cursor. Mail may change between pages.

A page with `complete: false` is partial. Outlook search stops at 1,000 matches, so reaching that cap returns an incomplete page without a cursor. Use narrower search terms. A failed or throttled page also leaves prior results incomplete. Respect the indicated wait before retrying. If a result is too large, reduce the page size and restart. A single response over the 1 MiB provider limit fails even for a single message.

The object shares [Outlook limits](https://learn.microsoft.com/en-us/graph/throttling-limits#outlook-service-limits) across connections to one mailbox. It permits four concurrent reads and counts 10,000 requests across the current and previous ten minute buckets. The mailbox digest, counters and retry times are shared across grants, so revoking one grant preserves active throttles. A shared alarm prunes expired buckets on minute boundaries after both the counting window and any retry delay end. Object activation and reads also prune expired rows. Only 429 and 503 responses permit automatic retries, up to two, with a fresh authorization check each time. Longer [Retry-After delays](https://learn.microsoft.com/en-us/graph/throttling) are returned to the caller.

## Maintaining consent

Keep the eight operations in revision 1 of `mail.read` fixed. Put new capabilities and broader targets, fields or effects behind separate opt-ins even when their delegated scopes overlap. Retain the original narrow operations. Translations leave grants intact. Bump the transport revision when changing how a step reaches Graph. Check the locked route and wire fixtures before shipping.

Shared mailbox access, attachments, writes, sending and MIME import have no operation here. This set requests no application permissions, `Mail.ReadWrite`, `Mail.Send` or `Mail-Advanced.ReadWrite`. The wire tests use synthetic responses. A particular tenant's consent, mailbox availability and service behavior require separate verification.
