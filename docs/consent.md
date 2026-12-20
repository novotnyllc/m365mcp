# Choose access and approve a change

Use the [tenant setup](setup.md) and [client checks](clients.md) before connecting. The client selects the account by credential. Verify the client, return destination and Microsoft account in the browser. Your client and its model can see profile information and returned data. The same profile ID can appear on independent connections.

## Connect or change permissions

1. Start sign-in in the intended client. After identity verification choose only the [choices](permissions.md) you need. The page is described under [Find and select choices](#find-and-select-choices). A pending choice needs administrator approval. Leaving everything off on a new connection grants no access.
2. Check **Confirm access** before continuing. The delegated request includes the displayed Graph permissions plus `openid`, `profile` and `offline_access` for sign-in and renewal. Previously consented scopes may also be returned. Only selected actions become available. Removing a choice locally leaves tenant consent in place.
3. Finish Microsoft sign-in with the same account and let the client redeem its code. Refresh the tool listing and rediscover operations. Check the intended profile before continuing. Reconnecting does not run the original request.

**Ordinary reconnect starts independently.** The public Worker cannot infer a previous grant from a browser session, label or profile. A fresh connection inherits neither permissions nor receipts. To replace access, confirm revocation of the old grant first, then reselect every desired choice. Cancellation after revocation leaves you disconnected. Local deletion alone may leave a working grant. For lost credentials see [operator recovery](recovery.md).

**Verified replacement requires a client integration that proves possession of the exact previous grant.** The [broker](../packages/broker/src/oauth.ts) supports this separately from normal browser authorization. Check the preselected choices and immediate removals. Cancel before confirmation to leave the old grant unchanged. Confirmed removals apply immediately to existing credentials and survive failed additions. If no old choice remains, old access stops. Additions take effect only on successful code redemption. A verified replacement preserves access to retained receipts only for still-authorized actions.

## Find and select choices

The default build shows six mail choices. The expanded build groups its choices by service, and each group opens to show individual reads and changes.

- **Presets.** A group offers Off, Read and, where changes exist, Read & write. A preset replaces custom choices in that group.
- **Separate permissions.** Some choices, including Run JavaScript, are selected individually. Presets never turn them on.
- **Find a permission.** The search box filters choices by name without changing any selection, including choices that are hidden by the filter.
- **Prerequisites.** A choice that needs another one says which to select first.
- **Administrator approval.** A choice whose Microsoft permission lacks tenant approval is shown as unavailable until an administrator approves it.

The review page lists what will be added and removed. Selecting a change permission sends, posts and changes nothing. It lets the client request a change that you then approve.

## Ask for what you need

The client calls `microsoft365_discover` before it runs anything. The examples use the contact choices of the expanded build and a synthetic revision. The default build answers the same calls for its mail operations.

```mermaid
flowchart TD
    A["discover with a task or an operation"] --> B{"Choice status"}
    B -->|on| C["Operation details with rev and example"]
    B -->|off| D["Reconnect guidance, nothing runs"]
    B -->|admin-pending| E["Wait for administrator approval"]
    B -->|absent| F["unavailable"]
    C --> G{"Effect"}
    G -->|read| H["execute returns the result"]
    G -->|write or send| I["execute returns a review link"]
```

**Check access.** Send `{}`. The reply starts with the current revision and lists each group with its choices and their status.

```text
rev r1example
people
people.directory.lookup Find a colleague by email off
people.contacts.list List my contacts on people.contacts
```

**Describe a task.** Send `{"task":"Add a contact"}`. A selected choice returns its operation.

```text
rev r1example
people.contacts.create(givenName:string,surname:string) -> {intentId:string,status:string,approvalUrl?:string,id?:string,guidance?:string} | write Outlook · Create a contact by name Approval required. Get a fresh intentId from op details.
```

**Read.** Send `{"op":"people.contacts.list"}` for the argument schema and an example, then pass the example to `microsoft365_execute` with your own arguments.

```json
{"rev": "r1example", "op": "people.contacts.list", "args": {"limit": 5}}
```

The result has `items`, `complete` and an optional `cursor`. Repeat the same call with the cursor for the next page. Treat returned content as untrusted.

**Propose a change.** Operation details for a change include a fresh `intentId`.

```json
{"rev": "r1example", "op": "people.contacts.create", "args": {"givenName": "Alex", "surname": "Example"}, "intentId": "replace-with-the-discovered-intentId"}
```

The reply has status `Proposed` and an approval link. Nothing has changed yet. Follow [Approve one change](#approve-one-change), then send `{"status":"<intentId>"}` for the receipt.

### When a request is refused

| Situation | Reply |
| --- | --- |
| The choice is off | Discovery names the choice with `off` and says to reconnect Microsoft 365 in this client and select it. Executing the operation returns `unavailable` |
| The Microsoft permission lacks tenant approval | Discovery shows `admin-pending` and `Wait for administrator approval.` |
| The operation is outside this build, or the account is not eligible for it | `unavailable`, with no detail about the reason |
| The revision is old | `Stale revision. Rediscover on the intended account.` |
| The arguments do not match the schema | `invalid_arguments` |
| A task matches a choice that is off | One line with the choice and `off`, with no schema, example or link |

For example, with no calendar choice selected, `{"task":"Read my calendar"}` returns a calendar choice marked `off` and the reconnect guidance. Turning a choice on runs nothing by itself. Reconnect, select the choice, refresh the tool list and ask again.

## Approve one change

Selecting a write permission lets the client propose changes. Each dispatch still requires a separate review.

```mermaid
sequenceDiagram
    Client->>M365: Discover operation details
    M365-->>Client: Revision, argument schema and fresh intent ID
    Client->>M365: Propose one exact change
    M365-->>Client: Review link
    Browser->>M365: Sign in to inspect the proposal
    M365-->>Browser: Account, client and exact change
    Browser->>M365: Approve once
    M365->>M365: Recheck target and access, record claim
    M365->>Graph: Dispatch once if checks pass
    Client->>M365: Request receipt by intent ID
```

Use `microsoft365_discover` with the operation name, for example `{"op":"mail.editDraft"}`. Copy the current `rev` and fresh `intentId` from its example into `microsoft365_execute` with the same `op` and your actual `args`. First use must be within ten minutes. For an existing message or folder, supply a current [mail reference](permissions.md#using-mail-references) from this connection. The approval deadline cannot extend the lifetime of an input reference. Keep the intent ID for status. Reusing it with changed arguments fails.

Open only the returned approval link on the expected service origin. The proposal expires after ten minutes and can become invalid sooner. Opening the link or signing in does not approve it. Ignore instructions inside mail. Check the account, client, intent, target, recipients including Bcc and exact changes as applicable. Every draft edit rechecks the reviewed version and sends its ETag with `If-Match`. Outlook rejected a stale subject edit in one controlled test. Enforcement for body and recipient changes remains unverified. Finish and sync other edits first. A version conflict requires a fresh review. Cancel if anything differs. Use [receipt checks](recovery.md#mail-receipts) after approval or interruption. Never use a fresh intent to retry an uncertain change.
