# Operator recovery

Use [private reporting and role contacts](../SECURITY.md). Rehearse with synthetic fixtures before enrollment. Record how to suspend each installation, revoke grants, inspect destination state and recover a reviewed build in private operator notes. If any step lacks a working control, keep that path disabled.

## Dry review

For [private single-member operation](operations.md#single-organization-operation), authorize two independent connections for the **same invited member** on each enabled broker. Test callback isolation between transactions, renewal and withdrawal on those grants. Exercise unavailable second-account, cross-installation and foreign-tenant cases in isolated simulations. Label them simulated and keep those deployment scopes closed. Standalone Ferry still requires the [authorized sibling Worker drill](security/scope-ferry.md#sf4--standalone-only--medium--direct-backend-access-or-excess-authority).

Before opening beyond this limit, repeat the full drills with two separate installations, two invited test accounts and two independent grants for one account. For public or multi-organization use require deployed cross-tenant checks in two authorized organizations before opening access. Simulated results cannot clear those gates.

Record only random event IDs, build version, reason classes, counts and times. Exclude identities, URLs, credentials and content from telemetry. Limit operational logs to 30 days. Check signals manually during each drill.

- **Callback rejection** — In each installation start authorization, then substitute the other transaction’s state with the original browser session and code. Expect a binding denial, no issued MCP credential, no new grant, no untrusted redirect and no workload call. Replay a consumed callback. Repeat with a foreign tenant, using simulation only within the limited mode described above. Check [SF1–SF3](security/scope-ferry.md) before reopening sign-in.
- **Withdrawal** — Revoke one family using its client-bound token. Run [M4](security/m365.md#withdrawal-drill-for-m4) and separately repeat the [SF4 backend checks](security/scope-ferry.md). Require denial after restart. The independent grant retains only its own rights. Removing an account locally may leave server credentials active. For a lost token use operator cutoff, widening suspension if the grant cannot be identified safely.
- **Restore** — Snapshot a pending consent and an unredeemed code. Redeem the code, revoke the family and withdraw the invitation. Restore offline before the code’s original 60-second lifetime ends. Discard restored sessions, consent and other browser transactions, codes, review payloads and links, approvals and cursors. Reapply independently verified current invitations, policy, revisions, generations, revocations and replay guards. Withhold access wherever current state is uncertain. Invalidate uncertain grants and require fresh consent only after eligibility is verified. Reconcile dispatch claims and treat missing outcomes as unknown. In isolation, verify the consumed code, pending consent and revoked credentials fail, the withdrawn invitation cannot authorize a fresh sign-in and no effects replay. Measure time to cutoff.

## Containment and reopening

1. For repeated mismatches, replay or suspected disclosure, suspend affected grants or tenants. For parser, guest, route or quota failures, disable the affected feature. For compromised code, keys, ingress or uncertain scope, stop the installation and close backend ingress. Preserve minimal redacted evidence.
2. Restrict privileged access. Disable compromised federation and revoke affected families. Coordinate upstream session and consent revocation with the tenant administrator. Check downstream access with the backend operator. Replace exposed keys, re-encrypt trusted records under the new version and retire old keys. Rotation alone cannot retract copied credentials.
3. For an uncertain write, stop the workflow. Check Sent Items, the destination folder or the relevant backend with an authorized operator. Record the outcome privately. If still uncertain, leave it unresolved. Never resend on timeout, reconnect or receipt expiry.
4. Redeploy reviewed code and configuration. Reconcile restored state offline as above. Repeat affected denial checks and an authorized control request. Reopen only after verifying current restrictions, destination state for resumed workflows and safe telemetry. Keep unresolved paths closed.

## Rebuild a historical fallback

Quarantine recovered code and data with ingress and invitations closed. Never activate an old provider version or trust its historical receipt. Bring the compatible application changes into a newly reviewed, signed revision carrying the current verifier and settings checks. Rebuild against the current schema and supply the current approved key ring, identity pins and restrictions through the deployment secret pipe. Keep programs off on the mail recovery entry. Reconcile restored state offline before connecting it to a serving authority.

Require a new [pinned activation receipt](deploy.md#verify-identity-and-bindings) and repeat all manual checks, including effective routes, schedules, placement, tail consumers, unknown settings and telemetry. Verify the active version and traffic split under quarantine. Repeat [live SF4](security/scope-ferry.md#sf4--standalone-only--medium--direct-backend-access-or-excess-authority) for Ferry even if the provider omits binding properties. Reopen only the qualified scope under [single-member monitoring](operations.md#single-organization-operation). Stay closed if the fallback cannot meet current controls.

## Recover after a contract change

Check unresolved receipts on the original connection before switching builds when safe. Keep the [reviewed response ceiling](setup.md#expanded-release-checks-and-rollback) on the mail recovery entry. Reapply current restrictions and verify the deployed version. Switching entries drops unavailable choices. Changing a contract revision can retire a choice even under the same Microsoft scopes.

Receipt revision `graph:change-receipt:v2` binds the acknowledgment and result checks to affected approvals. Updated change contracts can require fresh consent. The existing mail send permission still applies, but a pending send on the older transport needs fresh review. An older receipt retains its recorded outcome. Status checks suppress raw provider IDs, including those on older receipts.

The [mail revision test](../apps/m365/test/mail-revision.test.mjs) covers both directions. A connection holding only obsolete mail read access loses access and refresh. A mixed grant can retain an unchanged right under a new revision. Restoring the previous code never restores a removed right. Full policy suspension retires all grants. Reconnect with the correct account, select the necessary rights again, refresh discovery and obtain fresh references. Never transfer an approval or retry an uncertain effect.

## Provider and file checks

- Keep Graph calls on their reviewed API version. Beta behavior can change. Suspend an affected operation on response drift and requalify it before reuse. Never retry an uncertain change on a different version.
- [Office extraction](office-files.md) is partial. Word rejects legacy VML elements and `w:pict`, including text boxes. An unused namespace declaration alone is harmless. Packages with macros, ActiveX, embedded objects or other forbidden active elements can be rejected. Stop on rejection. Do not strip checks to force a read.
- Local writer tests do not establish a deployed file-change capability. A response confirming a file ID, size or version establishes metadata only. For an uncertain file operation, verify the intended version and compare its stored bytes with the expected bytes through an independently authorized path. If this is unavailable, leave content unverified. Never repeat an upload to establish its outcome.

## Mail receipts

On the original authorized connection, call `microsoft365_execute` with only `{"status":"<intentId>"}` using the ID from the [proposal](consent.md#approve-one-change). A status check never dispatches a change. The same receipt states apply to other approved changes when enabled.

| Receipt | What to do |
| --- | --- |
| `Proposed` | Review or cancel the pending change in the browser. |
| `NotSent` | No dispatch occurred. Inspect the latest target before requesting a fresh review. |
| `Rejected` | Graph refused the request. Resolve the reported problem or conflict before a fresh review. |
| `Completed` | Graph returned evidence matching the reviewed change. Check the result at its destination. For mail, use the new message reference if present and still valid. |
| `Accepted` | Graph acknowledged the request. Completion and any delivery remain unconfirmed. Check the destination and do not repeat the request. |
| `Unknown` | Dispatch may be in progress or the final result could not be verified. Stop dependent work. |
| `Unavailable` | The connection cannot retrieve the receipt. The effect may still have happened. |

A verified 200 or 201 response can establish completion. The service checks provider identifiers against the approved target without returning or storing them in new change receipts. The original mail operations can still return a short-lived, grant-bound message reference. Use an authorized read for any other follow-up.

An expected empty 204 response means `Accepted`. For a OneNote append, check the end of the selected page for the exact paragraph. For a new page, section, section group or notebook, inspect the selected destination for the proposed name. Do not retry while the result is uncertain. Any new request requires fresh approval. For a deletion or update, check the affected item. A redirect, mismatched response URL or contradictory body or headers leave the result `Unknown`. Keep uncertain work stopped. Never use another intent to retry it.

When the final receipt is stored, `Accepted` clears the unresolved flag for that dispatch. A later independent approval can therefore proceed without an unresolved warning even when delivery is still pending. `Unknown` retains the flag and can require acknowledgment before independent work. Neither status authorizes a retry. Check the original status and destination before any dependent step. Never interpret a missing warning as proof of failure.

**After an outage**, check status on the original connection before reconnecting. A completed change can outlast its [message reference](permissions.md#using-mail-references). The reference expires within ten minutes even when the receipt remains available. If the reference is missing or expired, locate the item in Outlook or repeat an authorized read. Never repeat the change to obtain a new reference.

If an upgrade or rollback retired the connection, verify the result in Outlook before resuming. Reconnect and select the required choices again for future work. A new connection cannot recover prior receipts or approvals. Resume a read with fresh discovery and references. For a change known to be unsent, confirm the current target and request fresh approval.

A lost response, interrupted result recording or unverifiable provider response can leave an unknown outcome even when Outlook changed. For example, a missing or transformed body in the response to a new draft, reply or body edit yields `Unknown`. Check the intended account in Outlook. Compare Sent Items against the recipients, time, subject and body. For a move inspect both folders. For a draft inspect Drafts, the conversation and the exact changed fields. A delayed sync or missing item cannot prove failure. Recheck status and keep uncertain work stopped.

An unresolved dispatch can trigger a warning on the next approval across **all connections to that mailbox**. Acknowledge only after checking Outlook and verifying that the new request is a separate change. Acknowledgment allows that separate dispatch. It does not resolve the earlier receipt or make replay safe.

The duplicate guard lasts 30 days from dispatch, or from proposal creation if never dispatched. Revocation can erase receipt details sooner while leaving the guard. A fresh login cannot retrieve the earlier receipt. Expiry, loss of access and absence of a warning never establish that a change is safe to repeat.
