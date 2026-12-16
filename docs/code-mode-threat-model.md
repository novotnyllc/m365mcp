# Microsoft 365 Code Mode threat model

## Assets and boundaries

Protect delegated Graph credentials, service tokens, approval decisions,
private Microsoft 365 records, submitted code, the integrity of each action,
and the deployment's launch budget. Treat every client, generated program,
upstream response and guest output as untrusted input. A legitimate client
may be confused by instructions inside a message, invite or file.

```text
MCP client / browser → optional Cloudflare → public ACA broker → Entra
                                           │          ↘ Cosmos sessions/auth_state
                                           ├─ loopback listeners → Microsoft Graph
                                           └─ signed HTTPS → private ACA controller
cleanup schedule ─────────────── cleanup-only signed HTTPS ──┘  │
                                           Cosmos analysis/leases ←┤
                                     dedicated sandbox group ←─────┘
                                    one guest, one framed execution
```

The public app includes the sidecar and both listeners. These containers
share the managed identity and network boundary. Compromise of any is a
potential compromise of all grants. The app identity can modify and delete
grant and action state. Its federation grants access to the dedicated Entra
application. The controller identity alone operates the sandbox group and its
separate launch ledger. The cleanup job has a separate signing key and no
launch authority. Guests get neither identity, token, key, storage mount nor
managed network link.

Trust the approved code, dependency pins, workflow, publisher, release
operator, Entra, Azure control and data planes, and the configured TLS
terminators. Cloudflare can see traffic if proxying is enabled. Its shared
address ranges alone do not authenticate a zone. Require explicit review of
all operators with deployment, exec, identity, registration, grant database,
ledger, backup or restore privileges. These parties can undermine isolation
or undo a recorded decision. The integrity and freshness of the databases
depend on their administrators.

An approval requests one Graph scope plus `openid profile`. [Entra can
return earlier consents](https://learn.microsoft.com/en-us/entra/identity-platform/reference-breaking-changes#august-2021)
in the same token. Treat that opaque bearer as potentially carrying the
entire reviewed inventory. The broker checks the returned scopes and
discards refresh material. Only the stored grant, pinned policy and
single-use approval of the exact operation and arguments authorize dispatch.
The trusted listener receives the bearer for that dispatch. Compromise of
the broker or listener could expose broader permissions until token expiry.

## Threats, controls and residual risks

| Threat | Required control | Residual risk and response |
| --- | --- | --- |
| A public client impersonates an app or steals a redirect | Verify the exact registration, origin, PKCE, state, callback, issuer, tenant and subject. Allow a runtime port only on registered portless HTTP loopback IP redirects. Match the approved URI at redemption. Show the client ID and return address. | A public client ID cannot attest the local process. Cancel unexpected requests. Revoke suspect grants and Entra sessions. |
| A selected read tier gives a broader delegated scope | Enforce the selected groups, policy revision, operation, exact arguments and effect server-side. Reveal write-capable scopes. Recheck authoritative grant state before each read, before launch and before returning data. | Entra tokens may include additional permissions. A compromised trusted listener could misuse them. Revocation cannot recall an already delivered response or a dispatched mutation. |
| A client bypasses search or smuggles a nested operation | Use deterministic local discovery, strict envelopes, grant-bound cursors, fresh inner RPCs and pinned listener policy. No free-form Graph paths, batch operations, upload or download handoffs. | Old grouped grants keep their original interface until expiry. Limit that exposure with the fixed sunset and earlier revocation. |
| A message induces an unintended action | Only three immutable operations can reach a browser approval. Require fresh authentication with a signed ID-token `auth_time` within the new challenge window, the same tenant and account, short-lived proof, explicit confirmation and a conditional single-use claim. Reject hidden controls and render exact escaped content. | A person can still approve a misleading request. Display names can be ambiguous. Mail uses the verified account, with unverified outgoing SMTP address. Treat unknown outcomes as potentially complete. |
| A request, reply or approval is replayed | Bind each operation to the grant, client, policy and arguments. Use encrypted approval state, per-effect guards, no transport replay, no automatic Graph retries and status-only duplicates. | There is no cross-grant exactly-once guarantee. Do not resubmit after timeout, change IDs or reconnect to retry. Reconcile with the account before any new action. |
| A program extracts data or impersonates the controller | Project only approved days and flags. Execute only in a fresh Azure sandbox from the verified disk, with enforced Full inspection, default Deny and no exceptions. Refuse credentials, ingress, volumes, snapshots and unexpected configuration. Run a non-root QuickJS child with no host APIs, 64 MiB heap and CPU and wall limits. | The complete submitted source can contain earlier results. Keep secrets out of programs. A runtime or platform compromise could expose the invocation. Pause on changed provider behavior. |
| A guest emits malformed or sensitive results | Use private binary framing, one response, strict lengths, UTF-8, closed schema, count and date bounds and trusted progress only. Discard diagnostics and stderr. | An aggregate can encode input bits and a program can lie about totals. Output validation bounds size and shape. It cannot guarantee truth or declassification. Only the authorized client receives it. |
| A caller exhausts capacity or forges a launch | Use action-specific HMACs, origin binding, deadline and one durable request claim. Reserve before reads. Serialize against stop and cleanup. Limit parallel work to one per grant, two per tenant and four total. Keep reconciliation independent. | Repeated denials, cold starts, compromised signing keys or billing delay can still cost money. Monitor the [capacity assumptions](code-mode.md#capacity-and-cost-assumptions), scheduled job failures and remaining headroom. |
| A revised deployment restores broader access | Verify all image attestations and disk binding. Check active revisions, identity attachments, inherited authority, credentials, controller origin, ports and Strong Cosmos configuration. | A stale backup can restore revoked grants or erase duplicate guards. Keep admissions paused, revoke affected grant families and reconcile launch and action records before restoring traffic. Never roll back a live ledger or activation decision with an old database copy. |

## Cleanup incidents

Treat a failed scheduled job, unexpected guest, missing acknowledgement,
unresolved lease or inconsistent inventory as an incident. [Pause new
launches](deploying-m365mcp.md#pause-recover-and-resume-analysis), retain the
reservation and charges, keep the scheduled job enabled and preserve the
opaque run ID and provider evidence under restricted access. Never log or
attach source, records, request bodies, tokens or stdout to an incident.

1. Check the subscription, dedicated group and active controller revision.
   A reservation that expired before launch can be reclaimed automatically.
   This exception never applies after a launch is claimed.
   Inspect every inventory page, labels and lease stages. Verify there are no
   unexpected snapshots or volumes. Never delete an unrelated resource, reuse
   an unidentified guest or issue another create for the same run.
2. For a known guest require a successful DELETE 204, GET 404 and complete
   inventory confirming absence. A recorded 204 lets reconciliation repeat
   verification. A missing acknowledgement or auto-deletion before that record
   leaves the run quarantined even if subsequent lookups return 404.
3. For an unknown create, a unique matching run label can recover its ID.
   Record the ID before deleting. An empty inventory cannot exclude a late
   create. The two-minute service deletion timer can also remove a guest before
   the next 15-minute sweep. No timeout, empty list or cost estimate clears it.
4. If automated evidence is unavailable, obtain provider confirmation for
   the exact group, run and time window. Require confirmation that no late
   provisioning, live resource or retained state remains. Keep launches paused
   if evidence is incomplete. For a confirmed incident require a restricted,
   independently reviewed recovery change for the specific lease, preserving
   immutable claims, counters, stop state and all unrelated leases. There is
   no general reset command. Reconcile charges and repeat a clean scheduled
   sweep and access check before authorizing resume.

## Verification and release

The synthetic protocol, approval, browser, ledger, runner and SDK tests cover
ordinary and denied operations, disconnect, replay, stale credentials, response
minimization and ambiguous cleanup. The SDK checks inspect serialized options
and reject unsafe readback. They do not measure live billing, platform latency
or the behavior of a production tenant. Verify the actual deployed configuration
with the [operator checks](deploying-m365mcp.md#verify-the-deployment). Repeat
independent Daybreak Blue and Mythos reviews after the last corrections. Record
both deployment decisions for the exact candidate before production release.
