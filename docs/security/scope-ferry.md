# Scope Ferry and shared broker

[Review criteria](../../SECURITY.md) · [Recovery](../recovery.md)

An untrusted MCP client reads resource and authorization metadata, opens browser authorization and presents opaque credentials at the Worker. The invited user approves the client and signs in through Entra. The broker handles the callback, code exchange, refresh and revocation. A single SQLite Durable Object per installation orders grant changes, dispatch and result release. Trust Entra for identity, tenant administrators for consent, and Cloudflare and the operator for runtime and build integrity.

- **Standalone** forwards only to one independently protected MCP backend. Trust that backend to enforce delegated authorization and protect its own bearer and responses. It needs no M365 service or Graph catalog.
- **Embedded** dispatches directly to [Microsoft Graph](m365.md) from the object. The standalone ingress rules apply only to the independent backend.
- Share code only. Separate Worker identities, OAuth issuers, resources, app registrations, storage and keys. Try each installation’s credentials at the other. Require rejection before workload access.

## Pinned clients

The [broker](../../packages/broker/src/clients.ts) accepts two exact client identifiers. Codex is the ordinary client. Connection check is a native public client whose document the broker serves at the issuer origin followed by `/clients/connection-check.json`. It exists for a short operator check of the sign-in and token path. The broker fetches no client document, so a caller cannot introduce a third client.

Treat both identifiers as public names that any process can present. A matching identifier is evidence of nothing about the caller. Authorization rests on the invited user's Microsoft sign-in and on the reviewed consent page, which names the client. Check the following for both installations.

- **Separate credentials.** Codes, access tokens and refresh tokens are stored under digests tied to the client. Present each Connection check credential as Codex and each Codex credential as Connection check. Require denial with no effect on the other client's grants.
- **Separate families.** A replacement needs proof of a grant held by the same client. Revoking one client's credential leaves the other client's grants for the same person in place.
- **Same rights.** Neither client receives additional scopes or choices. The single OAuth scope is `mcp` for both. Local rights still come only from policy and selection.
- **Short life.** A Connection check grant ends 2 hours after its code exchange. Refresh rotates credentials inside that limit and never moves it. Test the cutoff at equality.
- **Redirect.** Connection check accepts `127.0.0.1` with an explicit port. Reject `localhost` and every other host for it.
- **Rollback.** Activating a build that knows only Codex retires Connection check grants before any token can be used and clears pending sign-ins and approvals. A later upgrade requires fresh consent.
- **Upgrade.** A grant stored before client pinning is treated as a Codex grant only when its recorded version equals the exact single-client policy and catalog digest. Any other unpinned record is retired. Never infer the client from a stale version.

Remaining exposure is that a local process can start a sign-in under either name. A user who approves a sign-in they did not start grants that process the selected access until the grant ends or is revoked.

## Consent and failure traces

For each installation verify either [individual consent](../individual-consent.md) or [tenant approval](../setup.md#obtain-tenant-approval-separately). A single invitation does not limit a tenant-wide Microsoft grant to one person. Reconcile that grant separately from local access. The reviewed response ceiling bounds accepted scopes. The approved subset and local policy constrain selectable rights. Reject an incomplete dependency set. A broader returned token cannot select a right.

Use the private [aggregate counters](signals.md) before and after synthetic checks. Keep invocation logs, tails and payload capture off. No identities, codes, tokens or content belong in observations. Each reason saturates at 1,024 per UTC day. The query covers today and six earlier days. Missing observations cannot prove success, especially after interruption or storage failure.

| Drill | Expected boundary and response |
| --- | --- |
| Swap browser state between sessions | Expect `callback_binding` before token exchange. A bound callback with an uninvited identity instead fails identity verification. Neither returns an MCP code. Restart sign-in and investigate repeated failures. |
| Change the local federation pin | Expect `worker_identity` and zero Entra token requests. Keep access closed until the deployed identity and Entra trust agree. |
| Replay a spent refresh token | Expect `refresh_reuse` and denial of the affected generation after restart. Verify an independent grant still works. Revoke affected credentials and investigate possible exposure. |
| Withdraw access during renewal | Activate current restrictions and resume the delayed response. Check for stale denials and zero subsequent workload dispatch under the withdrawn grant. Verify the destination separately for any earlier dispatch. |

Run the [OAuth](../../packages/broker/test/oauth.test.mjs), [identity](../../packages/broker/test/entra.test.ts), [state](../../packages/broker/test/state.test.mjs) and [dependency](../../packages/broker/test/dependencies.test.mjs) fixtures. Independently qualify live redemption and renewal, real client routing, revocation, backup retention and [rollback](../operations.md#close-and-roll-back). If current restrictions cannot be verified, keep ingress closed and [reconcile offline](../recovery.md#dry-review).

## Shared checks

| ID, likelihood and impact | Exercise and pass condition | Signal and remaining exposure |
| --- | --- | --- |
| SF1 · Medium · stolen authorization | Pin reviewed client metadata, exact redirect and resource. Reject dynamic registration and arbitrary metadata retrieval. Show client, destination, redirect and scopes before Entra. Require an unframeable, CSRF-protected approval POST. Separate the two OAuth legs with independent state and S256 PKCE. Swap tabs, change redirect, verifier or resource and replay callbacks. No invalid transaction yields credentials or an untrusted redirect. | Review callback binding denials. An approved client can misuse its access. |
| SF2 · High · wrong tenant or subject | Check signed ID token, issuer, audience, time and nonce. Require allowed tenant, invited tenant and object ID pair and signed member status. Pin subsequent authority. Try a guest, absent membership claim, foreign issuer and account switch. Deny each without connection disclosure. | Review identity denials. External policy changes can lag. |
| SF3 · Medium · Worker impersonation | Pin RS256 Worker OIDC to the exact Cloudflare account issuer, production Worker subject and `api://AzureADTokenExchange`. Before each redemption and refresh, compare a fresh native assertion with the broker’s `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` and require deployed execution. Verify zero token requests on mismatch. Entra independently verifies the signature and federated credential. Prove both in the authorized tenant for [single-organization operation](../operations.md#single-organization-operation). Require both in two authorized tenants before any public or multi-organization rollout. Fail closed for wrong issuer, subject, algorithm, audience, preview, sibling or missing binding. No app-only or secret fallback. | Compare federation settings and exchange failures. A copied assertion can survive until expiry. Redeployed code retains Worker identity. |
| SF5 · Medium · replay or stale access | Race rotating refreshes, revocation, restart and delayed renewal. Serialize renewal outside storage transactions. Require one rotation winner and atomic family cutoff on proven reuse or client-bound access or refresh revocation. Unknown and revoked tokens give the same success response. Recheck invitation, policy, scopes, expiry, generation and revision after waits, immediately before dispatch and before release. No resurrection on rollback or late output. | Review reuse and stale denials. A stolen bearer works until cutoff. |
| SF8 · High · unintended replacement | Give one person two grants in one client. Fresh authorization is independent. Never select a predecessor by cookie, URL, label, profile or client ID. Require proof of the exact grant and matching subject, client and resource. Compare generation, revision, policy and reviewed selection atomically at redemption. Race two replacements. Only one succeeds and retires its predecessor. Run the save checks below. | Review replacement conflicts. Client-only deletion gives no server signal and may leave a live family. |
| SF6 · Low · key, build or backup compromise | Restrict deployment, key and log access by role. Require MFA and review privileged changes, pinned dependencies, build inputs and configuration. Reject unexpected dependency or binding changes. Swap credentials, connection selections and identity hints across grants. Require authentication failure for each substitution. Rotate keys and verify intact records remain readable after old key retirement. Restore stale state offline and verify no withdrawn rights return. | Inspect access history, configuration differences and decryption failures. Trusted code can read plaintext. |
| SF7 · Medium · denial of service | Bound requests and pending state before allocation. Saturate a fixture, interrupt Entra, storage and upstream calls separately. Require bounded admission, no unchecked access or speculative retry, and recovery with restrictions intact. | Inspect quota, timeout and admission counts. One object outage can pause every tenant. |

### SF8 save checks

In a [private single-member installation](../operations.md#single-organization-operation), sign in twice as the same member in one client. Keep two independent grants. Revoke one, then verify its access and refresh fail after restart while the other can still renew and use only its original rights. Do not invite a second member to simulate separation. Record foreign-account and cross-tenant substitutions as simulated until exercised in authorized deployments. Before broader access require the [full recovery drills](../recovery.md#dry-review).

Ordinary browser sign-in creates an independent connection. Run the in-place cases only with an integration that proves continuity to the broker.

- Cancel before saving a proven replacement. Expect no change. Save a reduction and require an immediate local revision increment. Existing bearers and refreshes must enforce the reduced ceiling. Turn every choice off during refresh. Require family revocation and rejection of the late result.
- Confirm removals, then cancel or fail an addition. Removals must persist and unrelated rights on a live grant must still work. Activate additions atomically only at successful code redemption.
- Without proven continuity, revoke first for replacement and start fresh with all choices off. Warn before revocation and verify that cancellation afterward leaves the old grant disconnected.

## SF4 · Standalone only · Medium · direct backend access or excess authority

The [sample policy](../../apps/scope-ferry/src/backend.ts) admits a fixed read and a simulated write. The simulation changes no data. Scope Ferry has no Graph effect ledger or per-change browser approval. A different backend requires separate review of its contract, mutations and recovery.

Require the private service binding and a fresh [Workers OIDC assertion](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/) for each authorized fixture call. Close public, preview and alternate paths. Binding properties can be copied. Pin the deployed broker’s exact account issuer and Worker subject independently of the delegated bearer. Verify the RS256 signature against that account’s JWKS, the exact `urn:scope-ferry:fixture` audience, deployed execution and validity window. Leave access closed if any check is unavailable.

1. Install independently. With a valid synthetic backend bearer, require success through the authorized broker and denial directly and on alternate routes. Give a sibling identical binding properties. Require denial for a missing assertion, a different Worker and preview execution. Repeat the [local workerd test](../../apps/scope-ferry/test/binding.test.mjs) on the deployed boundary. Require the backend to reject Graph and MCP tokens, wrong audience and insufficient scopes even over trusted transport.
2. Validate returned delegated scopes on exchange and renewal. Intersect the frozen grant with current policy. Filter listings and enforce the reviewed method, tool, action argument, effect and target map on every call. With identical upstream scopes, try a sibling grant’s write, a mixed batch, changed tool and alternate selector. Repeat after removal, renewal and disconnect. Require zero forbidden forwards.
3. Strip caller credentials, including any supplied `X-Scope-Ferry-Identity`. Obtain the internal assertion through `BACKEND_OIDC` before the final grant check. Send it in that header with the delegated backend bearer only to the pinned fixture. Reject redirects. Seed synthetic token markers and inspect success, errors and logs for disclosure. Review route denials and backend ingress records together. A compromised backend can retain its bearer and data. A copied Worker assertion can be replayed over a matching binding until it expires in at most five minutes.

For live qualification use a dedicated, isolated fixture. The single-member option uses the same invited member for both independent grants. Keep writes disabled for a read-only installation and test their denial. Exercise successful simulated writes only in a separately authorized fixture. A second grant cannot substitute for a second Worker.

Obtain explicit authorization for a temporary sibling Worker with a distinct identity, the same binding properties and no public ingress. If the sibling check is unavailable, keep standalone Ferry closed even for one member. Record only version IDs, case names, result classes and counts. Verify a successful permitted read through the intended Worker, then denial of the same operation through a sibling with copied binding properties. Confirm the correct caller succeeds again. Remove any temporary sibling binding and verify the fixture has only the intended caller, no public routes and no preview access. If a negative test cannot distinguish an identity denial from a broken binding, keep access closed. Local success and a management API listing cannot establish live enforcement.

Compare `backend_denied` for a disallowed local call with `backend_failure` for a failed assertion, binding or response check. Verify counts against the [synthetic backend](../../scripts/fixtures/backend/index.test.ts). A failed response cannot establish whether a backend received the call. Close access and reconcile with its operator before resuming. Qualify private ingress and sibling rejection on the actual deployment.

## Custody checks

Use an opaque secure session cookie. Keep one-use purpose, state, return target, nonce and PKCE material server-side for at most ten minutes. Clear on use or invalidation. Keep Worker assertions in request memory only.

Store only digests of opaque MCP credentials. Enforce a one-use 60-second code, 15-minute access and rotating refresh with 30 days idle and 90 days absolute. A Connection check grant ends 2 hours after its code exchange instead. Spent refresh and redeemed code proof digests remain non-authorizing until the original absolute cutoff. Final retirement severs their lineage link. Test each cutoff at equality with cleanup paused. Honor earlier provider expiry.

Keep invitations and policy until withdrawn. Limit connection state to grant life except bounded replay and receipt records. Use versioned authenticated encryption for stored upstream credentials, connection selections and identity hints. Bind each record to its type, resource, client, tenant, subject, lineage and generation. Keep keys outside the object. During rotation retain earlier keys until all dependent records, including application receipts, have been re-encrypted or expired. Test old and new records before retirement. Treat unexpected `decrypt` failures as a reason to suspend access. Erase retired credentials. Verify provider retention, backup expiry and processing regions before enrollment.
