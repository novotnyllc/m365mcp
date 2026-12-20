# Outlook permissions and coverage

The [catalog](../packages/graph/src/catalog.ts) uses delegated permissions for the signed-in user’s own mailbox. Every connection uses `User.Read` for profile information. Tenant approval sets the ceiling. All six local choices start off. See [consent and approval](consent.md) for changing access and reviewing a proposed action.

| Choice | Local right | Graph scope | What it enables |
| --- | --- | --- | --- |
| Read mail | `mail.read` | `Mail.Read` | The eight reads below, including message text |
| File mail | `mail.move` | `Mail.ReadWrite` | Move one message to a different folder by ID. Use the returned **new** message ID. |
| Create new drafts | `mail.createDraft` | `Mail.ReadWrite` | Save a plain-text message in Drafts |
| Draft replies | `mail.createReply` | `Mail.ReadWrite` | Create an unsent reply to a non-draft in its conversation. Check Reply-To or, when absent, the sender. |
| Edit existing drafts | `mail.editDraft` | `Mail.ReadWrite` | Change selected fields of an existing unsent draft in place |
| Send new message | `mail.send` | `Mail.Send` | Submit a new plain-text message for delivery |

Keeping any one of the four `Mail.ReadWrite` choices requires that scope. Selecting **File mail** alone permits the target and destination checks for a move. It leaves general mailbox reads, drafting, editing and sending disabled. Enable **Read mail** separately to find messages and folders. Send prepared drafts and replies manually in Outlook. No operation sends an existing draft.

## Exact changes

Each [change](../packages/graph/src/mail-effect-contracts.ts) takes explicit arguments. New messages and new drafts require To, subject and body. Cc and Bcc are optional. A reply takes a source message ID and plain text. Inspect the resulting draft in Outlook before delivery. A move takes a message ID and destination folder ID. The [transport](../packages/graph/src/mail-effects.ts) uses fixed v1.0 routes and makes no automatic write retries.

For an edit, supply the draft ID and at least one change. A subject-only edit reads the draft version, subject and recipients without requesting the body, then patches only the subject. Each supplied recipient list replaces that entire list. An empty list clears it. Omitted lists stay unchanged.

A body edit replaces one unique, case-sensitive literal using `{"find":"Monday","replace":"Tuesday"}`. The service splices the original source, shows both versions and submits the entire resulting body field. For HTML the match must fit in one supported text node. The replacement is escaped and surrounding source, including line endings, is preserved. Only a limited set of typography rules is supported. Tags, attributes, entities, hidden or ambiguous targets, external stylesheets and unsupported styling can prevent an edit. Complex HTML may require editing in Outlook. The [body parser](../packages/graph/src/draft-body.ts) refuses sources over 120,000 UTF-16 units or HTML with more than 4,096 opening angle brackets. The complete proposal must also fit within 256 KiB before encryption.

The service rechecks the draft and its change key before updating. A detected conflict requires a fresh review. **A simultaneous or unsynced Outlook save to the same field can still be lost.** There is no atomic version condition on this PATCH. Finish and sync other edits first.

## Read mail

The [read catalog](../packages/graph/src/mail.ts) defines the operations. The [route lock](../packages/graph/openapi.lock) records the reviewed versions. Each read below uses a fixed GET under `https://graph.microsoft.com/v1.0/me`. These fields have stable endpoints and require no preview behavior. A failure never changes the version, account or permission request.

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

The object shares [Outlook limits](https://learn.microsoft.com/en-us/graph/throttling-limits#outlook-service-limits) across connections to one mailbox. It permits four concurrent mailbox requests and counts 10,000 requests across the current minute and the preceding ten one-minute buckets. The mailbox digest, counters and retry times are shared across grants, so revoking one grant preserves active throttles. A shared alarm prunes expired buckets on minute boundaries after both the counting window and any retry delay end. Object activation and reads also prune expired rows. Only 429 and 503 responses to the eight reads above permit automatic retries, up to two, with a fresh authorization check each time. Longer [Retry-After delays](https://learn.microsoft.com/en-us/graph/throttling) are returned to the caller.

## Maintaining consent

Keep the eight operations in revision 1 of `mail.read` fixed. Put new capabilities and broader targets, fields or effects behind separate opt-ins even when their delegated scopes overlap. Retain the original narrow operations. Translations leave grants intact. Bump the transport revision when changing how a step reaches Graph. Check the locked route and wire fixtures before shipping.

Shared mailbox access, attachments and MIME import have no operation here. No application permissions are requested. The wire tests use synthetic responses. Tenant consent, mailbox availability and provider behavior require separate verification.
