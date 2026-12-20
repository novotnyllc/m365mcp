# Permissions and coverage

Every operation belongs to one choice. A choice is off until the user selects it for one connection, and tenant approval sets the upper limit. See [consent and approval](consent.md) for selecting choices and reviewing a proposed change.

The Productivity Connector is built with one of two selections.

| Selection | Status | Groups |
| --- | --- | --- |
| Default | Served by the checked-in configuration | Outlook mail, described under [Default mail choices](#default-mail-choices) |
| Expanded | Opt-in candidate, enabled only by a deliberate build and tenant enrollment | Calendar, Excel, Files, Mail, Meetings, OneNote, People, SharePoint, Tasks and Teams |

Neither selection covers all of Microsoft Graph. An operation that is absent from the inventory below does not exist in that build.

## Generate the expanded inventory

Run the generator from the repository root with Node 26 and the locked dependencies. It reads no account, policy file or network.

```sh
npm ci --ignore-scripts
node apps/m365/scripts/release-policy.mjs --markdown
node apps/m365/scripts/release-policy.mjs --json
```

The Markdown summary has one row for each group with its read choices, change permissions and optional JavaScript choices, followed by the delegated Graph permissions. The JSON form is the complete inventory. The [generator notes](../apps/m365/scripts/README.md) define every field. This page quotes no totals because they change with each reviewed addition.

| JSON field | Meaning |
| --- | --- |
| `rights` | Every choice with its `effect`, which is `read`, `write` or `send`, and the Graph `scopes` it needs |
| `requiresAny` | Groups of other choices. One choice from each group must also be selected, usually a read that supplies the identifier |
| `requiresRights` | Choices that must all be selected as well |
| `programs` | Optional JavaScript choices and the reads each one supports. See [JavaScript reads](programs.md) |
| `delegatedScopes` | The Graph permissions the registration must list for this build |
| `scopeFingerprint` | SHA-256 over the sorted scope names, for comparison with the installer |
| `policyFingerprint` | SHA-256 over the rest of the inventory, for comparing two checkouts |

For example, the inventory lists `people.contacts.create` with effect `write` and scope `Contacts.ReadWrite`. Selecting it lets a client propose a new contact. It does not let the client list contacts, which is the separate choice `people.contacts.list` under `Contacts.Read`.

### Verify a build against its registration

```mermaid
flowchart LR
    A["Reviewed checkout"] --> B["release-policy.mjs --json"]
    A --> C["setup-entra.ts --manifest release"]
    B --> D{"Same scopeFingerprint"}
    C --> D
    D -->|yes| E["Continue with tenant verification"]
    D -->|no| F["Stop and reconcile"]
```

1. Run the generator twice on the same checkout and confirm identical output. Repeating the command produces identical bytes.
2. Compare `scopeFingerprint` with the value the [setup script](setup.md#expanded-release-checks-and-rollback) reports for the release manifest. A mismatch means the registration and the build disagree.
3. Compare `policyFingerprint` between the reviewed checkout and the checkout being built.
4. Run `node --test apps/m365/test/release-consent.test.mjs` to confirm every choice has consent text in each supported language and can be found by its label.

The fingerprints support comparison only. They do not show that a Worker is deployed, that a tenant granted consent or that any user selected a choice.

### How the expanded choices behave

- **One choice for each read and each change.** Selecting a change never grants the read that finds its target. The inventory names the read under `requiresAny`.
- **Presets cover reads and writes within a group.** JavaScript choices and other separate permissions are selected individually.
- **Every change needs its own approval.** Discovery marks a change with `Approval required`. The [approval steps](consent.md#approve-one-change) are the same in both selections.
- **Search uses selected sources only.** `search.permitted` has no permission of its own. It reads through the reads the user already selected and reports which sources it covered.
- **Saved Office files are a partial text extract.** See [saved Office files](office-files.md) for what the reader includes and rejects.

### Tracking changes in an owned business drive

Each change feed requires its own read choice and a current drive reference from `files.drives.list`. The list checks the signed-in owner. `files.owner.drives.delta` sends the selected drive ID in every request, including continuations. The `me` and `users` feeds address the account’s default drive, so they also require a root reference and verify that root before and after each page.

A change can omit its parent. If a parent appears, its drive ID must match the selection. A share pointer or conflicting drive type stops the page. A temporary change marker cannot open a file.

## Default mail choices

The [catalog](../packages/graph/src/catalog.ts) uses delegated permissions for the signed-in user’s own mailbox. Every connection uses `User.Read` for profile information. All six choices start off.

| Choice | Local right | Graph scope | What it enables |
| --- | --- | --- | --- |
| Read mail | `mail.read` | `Mail.Read` | The eight reads below, including message text |
| File mail | `mail.move` | `Mail.ReadWrite` | Move one message using a message reference and a folder reference. Use the **new** reference after the move. |
| Create new drafts | `mail.createDraft` | `Mail.ReadWrite` | Save an unsent plain-text draft with or without recipients |
| Draft replies | `mail.createReply` | `Mail.ReadWrite` | Create an unsent reply to a non-draft in its conversation. Check Reply-To or, when absent, the sender. |
| Edit existing drafts | `mail.editDraft` | `Mail.ReadWrite` | Change selected fields of an existing unsent draft in place |
| Send new message | `mail.send` | `Mail.Send` | Submit a new plain-text message for delivery |

Keeping any one of the four `Mail.ReadWrite` choices requires that scope. To file mail, select both **File mail** and **Read mail**. Only the folder reads can supply the destination reference. Moving into Deleted Items or one of its subfolders also requires the separate removal choice in a build that offers it. Review both folder paths before approving. Outlook must supply a stable Internet message ID before a move, even for a draft. If this check fails before dispatch, file the message manually in Outlook. If the move was dispatched and the result cannot be matched to the original message, follow the [receipt checks](recovery.md#mail-receipts) before taking any further action. Send prepared drafts and replies manually in Outlook. No operation sends an existing draft.

## Exact changes

Each [change](../packages/graph/src/mail-effect-contracts.ts) takes explicit arguments. New messages and new drafts require `to`, `subject` and a plain-text `body`. Sending a new message with `mail.send` always requires at least one address in `to`. With a To address, `cc` and `bcc` are optional.

To save a draft before you know the recipients, use `mail.createDraft` with `"to": []`. Omit `cc` and `bcc` or pass empty arrays. Check that To, Cc and Bcc each show **(none)** on the approval page. No address is inferred. You can add recipients later in Outlook or use the temporary draft reference for a separately approved `mail.editDraft`. Neither action sends the message. Send the finished draft manually in Outlook.

A reply takes a source message reference and plain text. Inspect the resulting draft in Outlook before delivery. For a move, pass the message reference as `id` and the folder reference as `destinationId`. The [transport](../packages/graph/src/mail-effects.ts) uses fixed v1.0 routes and makes no automatic write retries.

For an edit, supply the draft reference and at least one change. A subject-only edit reads the draft version, subject and recipients without requesting the body, then patches only the subject. Each supplied recipient list replaces that entire list. An empty list clears it. Omitted lists stay unchanged.

A body edit replaces one unique, case-sensitive literal using `{"find":"Monday","replace":"Tuesday"}`. The service splices the original source, shows both versions and submits the entire resulting body field. For HTML the match must fit in one supported text node. The replacement is escaped and surrounding source, including line endings, is preserved. Only a limited set of typography rules is supported. Tags, attributes, entities, hidden or ambiguous targets, external stylesheets and unsupported styling can prevent an edit. Complex HTML may require editing in Outlook. The [body parser](../packages/graph/src/draft-body.ts) refuses sources over 120,000 UTF-16 units or HTML with more than 4,096 opening angle brackets. The complete proposal must also fit within 256 KiB before encryption.

The service reads the draft and its ETag before the review. The update sends that exact tag in an `If-Match` header, and a draft without a usable tag cannot be edited. A 412 response is recorded as a rejected conflict and needs a fresh review. A successful response must show a new change key and match the reviewed changes. In a [controlled test](security/m365.md#mail-checks-for-m2m4-and-m6) on one recipient-free draft in one organization, Outlook rejected a stale subject edit and preserved the newer version. **Finish and sync other edits first.** A save that Outlook has yet to sync is invisible to this check, so one of the two versions can still be lost. Enforcement of the condition by Outlook for body and recipient edits remains unverified.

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

Summaries contain a message reference, conversation reference, subject, sender address, receipt time and read status. Folder results include a folder reference, display name and counts of children and unread items. Only `mail.get` returns text, with a `truncated` flag when the body exceeds 4,096 UTF-16 code units. The service rejects HTML in place of the requested plain text. Treat all returned content as untrusted. The host and its model may retain released data.

### Using mail references

Copy `id` or `conversationId` exactly from the matching result. These are temporary references beginning with `ref_`. Raw Outlook identifiers and references for another connection, account or resource type fail. The same item can have different references in different results. Confirm the target from the returned details. For example, pass a matching `mail.search` result’s `id` to `mail.get`, then pass its `conversationId` to `mail.thread`. A folder-scoped message must still match its folder when opened or reviewed.

A reference lasts at most ten minutes. Paging and follow-up reads inherit the earlier deadline. Keep the original choice enabled and use the same grant revision. When a reference expires, rerun the authorized read. A [completed move or draft change](recovery.md#mail-receipts) can issue a fresh message reference for a direct read or another separately approved change. For example, with **Create new drafts** and **Edit existing drafts**, you can edit a draft from its creation receipt without granting general mailbox reads. [JavaScript programs](programs.md) accept only read-issued references.

## Paging and incomplete results

Each collection accepts a page size of 1–10, default 5. Repeat the operation, arguments and execution revision on the same connection with the returned `cursor`. The service keeps the [provider link](https://learn.microsoft.com/en-us/graph/paging) in an encrypted cursor record for up to ten minutes. A change to the grant, policy or transport can invalidate it sooner. Restart the read after an invalid cursor. Mail may change between pages.

A page with `complete: false` is partial. Outlook search stops at 1,000 matches, so reaching that cap returns an incomplete page without a cursor. Use narrower search terms. A failed or throttled page also leaves prior results incomplete. Respect the indicated wait before retrying. If a result is too large, reduce the page size and restart. A single response over the 1 MiB provider limit fails even for a single message.

The object shares [Outlook limits](https://learn.microsoft.com/en-us/graph/throttling-limits#outlook-service-limits) across connections to one mailbox. It permits four concurrent mailbox requests and counts 10,000 requests across the current minute and the preceding ten one-minute buckets. The mailbox digest, counters and retry times are shared across grants, so revoking one grant preserves active throttles. A shared alarm prunes expired buckets on minute boundaries after both the counting window and any retry delay end. Object activation and reads also prune expired rows. Only 429 and 503 responses to the eight reads above permit automatic retries, up to two, with a fresh authorization check each time. Longer [Retry-After delays](https://learn.microsoft.com/en-us/graph/throttling) are returned to the caller.

### Limits on expanded reads

These restrictions apply when the corresponding read is enabled.

- **Shared calendars** return only events marked with normal sensitivity. An empty page with a cursor can reflect filtering. Continue paging before concluding that no visible events remain. The service omits provider counts and references to hidden events.
- **People** returns names and email addresses for managers and direct reports only when Graph identifies a user. An untyped manager is unavailable. Direct reports skip contacts and empty or untyped records, even on short pages with a cursor. A label grants no lookup rights and does not prove tenant membership. Shared contacts require a separate verified member and current access to the selected folder.
- **Teams tags** require a user ID and a tenant ID matching the connection. If a selected tag membership changes users, select it again.
- **OneNote resources** accept only supported image and file elements in the selected page’s returned XHTML. The service constructs a Graph request from the resource ID and follows no embedded links. Plain text is limited to 4,096 bytes and JPEG to 10,000 bytes. Treat both as untrusted.
- **Planner group changes** require a matching group container even for removed plans. If Graph omits that evidence, the whole page fails and the change cursor does not advance.

## Maintaining consent

The earlier mail contracts had no ordinary production use. Existing test connections may need to [reconnect](consent.md). The local rights for `mail.read` and `mail.move` use revision 2. The unaddressed draft option moves `mail.createDraft` to revision 3. Both `mail.createReply` and `mail.editDraft` remain at revision 3. These changes add no Microsoft scopes. `mail.send` stays at revision 1.

On activation the broker drops choices with changed contracts. It retires a connection that has no remaining choices. Unchanged eligible choices can remain active with a new execution revision. [Rollback](recovery.md#mail-receipts) does not restore dropped choices. After reconnecting, refresh the tool list, discover the operation again and obtain new references.

Keep the eight operations in revision 2 of `mail.read` fixed. Put new capabilities and broader targets, fields or effects behind separate opt-ins even when their delegated scopes overlap. Retain the original narrow operations. Translations leave grants intact. Bump the transport revision when changing how a step reaches Graph. Check the locked route and wire fixtures before shipping.

Shared mailbox access, attachments and MIME import have no operation here. No application permissions are requested. The wire tests use synthetic responses. Tenant consent, mailbox availability and provider behavior require separate verification.
