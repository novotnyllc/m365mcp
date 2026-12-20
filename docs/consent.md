# Choose access and approve a change

Use the [tenant setup](setup.md) and [client checks](clients.md) before connecting. The client selects the account by credential. Verify the client, return destination and Microsoft account in the browser. Your client and its model can see profile information and returned mail data. The same profile ID can appear on independent connections.

## Connect or change permissions

1. Start sign-in in the intended client. After identity verification choose only the [mail actions](permissions.md) you need. A pending choice needs administrator approval. Leaving everything off on a new connection grants no access.
2. Check **Confirm access** before continuing. The delegated request includes the displayed Graph permissions plus `openid`, `profile` and `offline_access` for sign-in and renewal. Previously consented scopes may also be returned. Only selected actions become available. Removing a choice locally leaves tenant consent in place.
3. Finish Microsoft sign-in with the same account and let the client redeem its code. Refresh the tool listing and rediscover operations. Check the intended profile before continuing. Reconnecting does not run the original request.

**Ordinary reconnect starts independently.** The public Worker cannot infer a previous grant from a browser session, label or profile. A fresh connection inherits neither permissions nor receipts. To replace access, confirm revocation of the old grant first, then reselect every desired choice. Cancellation after revocation leaves you disconnected. Local deletion alone may leave a working grant. For lost credentials see [operator recovery](recovery.md).

**Verified replacement requires a client integration that proves possession of the exact previous grant.** The [broker](../packages/broker/src/oauth.ts) supports this separately from normal browser authorization. Check the preselected choices and immediate removals. Cancel before confirmation to leave the old grant unchanged. Confirmed removals apply immediately to existing credentials and survive failed additions. If no old choice remains, old access stops. Additions take effect only on successful code redemption. A verified replacement preserves access to retained receipts only for still-authorized actions.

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

Use `microsoft365_discover` with the operation name, for example `{"op":"mail.editDraft"}`. Copy the current `rev` and fresh `intentId` from its example into `microsoft365_execute` with the same `op` and your actual `args`. First use must be within ten minutes. Keep the intent ID for status. Reusing it with changed arguments fails.

Open only the returned approval link on the expected service origin. The proposal expires after ten minutes and can become invalid sooner. Opening the link or signing in does not approve it. Ignore instructions inside mail. Check the account, client, intent, target, recipients including Bcc and exact changes as applicable. Cancel if anything differs. Use [receipt checks](recovery.md#mail-receipts) after approval or interruption. Never use a fresh intent to retry an uncertain change.
