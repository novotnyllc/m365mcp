# Operator recovery

Use [private reporting and role contacts](../SECURITY.md). Rehearse with synthetic fixtures before enrollment. Record how to suspend each installation, revoke grants, inspect destination state and recover a reviewed build in private operator notes. If any step lacks a working control, keep that path disabled.

## Dry review

Use two separate installations, two invited test accounts and two independent grants for one account. Record only random event IDs, build version, reason classes, counts and times. Exclude identities, URLs, credentials and content from telemetry. Limit operational logs to 30 days. Check signals manually during each drill.

- **Callback rejection** — In each installation start authorization, then substitute the other transaction’s state with the original browser session and code. Expect a binding denial, no issued MCP credential, no new grant, no untrusted redirect and no workload call. Repeat with a foreign tenant and replay a consumed callback. Check [SF1–SF3](security/scope-ferry.md) before reopening sign-in.
- **Withdrawal** — Revoke one family using its client-bound token. Run [M4](security/m365.md#withdrawal-drill-for-m4) and separately repeat the [SF4 backend checks](security/scope-ferry.md). Require denial after restart. The independent grant retains only its own rights. Removing an account locally may leave server credentials active. For a lost token use operator cutoff, widening suspension if the grant cannot be identified safely.
- **Restore** — Take a synthetic snapshot before withdrawal. Restore offline after withdrawal. Compare current restrictions, generations, revocations and dispatch claims against the restored copy. If current state cannot be established, invalidate uncertain grants, require fresh consent and treat missing effect outcomes as unknown. Confirm old credentials fail and no effects replay. Measure time to cutoff.

## Containment and reopening

1. For repeated mismatches, replay or suspected disclosure, suspend affected grants or tenants. For parser, guest, route or quota failures, disable the affected feature. For compromised code, keys, ingress or uncertain scope, stop the installation and close backend ingress. Preserve minimal redacted evidence.
2. Restrict privileged access. Disable compromised federation and revoke affected families. Coordinate upstream session and consent revocation with the tenant administrator. Check downstream access with the backend operator. Replace exposed keys, re-encrypt trusted records under the new version and retire old keys. Rotation alone cannot retract copied credentials.
3. For an uncertain write, stop the workflow. Check Sent Items, the destination folder or the relevant backend with an authorized operator. Record the outcome privately. If still uncertain, leave it unresolved. Never resend on timeout, reconnect or receipt expiry.
4. Redeploy reviewed code and configuration. Reconcile restored state offline as above. Repeat affected denial checks and an authorized control request. Reopen only after verifying current restrictions, destination state for resumed workflows and safe telemetry. Keep unresolved paths closed.
