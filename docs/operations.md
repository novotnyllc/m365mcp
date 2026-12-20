# Operate the two brokers

Treat M365, Scope Ferry and the private fixture as separate deployments. Keep a private inventory of the account, zone, Worker IDs, active versions, approved code and config digests, SQLite namespaces and migration tags, client and resource IDs, key IDs, policy revisions and rollback targets. Keep secret values in the secret manager. Review every change against the current deployment and the [security contacts](../SECURITY.md).

For a single-member read deployment, keep invitations limited to the verified member and preserve read-only `approved` scopes and rights on updates and rollback. Retain the qualified `reviewed` response ceiling for renewal. After authorization changes, repeat [home registration and tenant grant verification](setup.md#verify-registration-and-grants-before-deployment) for the original consent mode. For [individual consent](individual-consent.md), verify as that member with `--verify-consent --consent individual-read`. For [tenant-wide consent](setup.md#obtain-tenant-approval-separately), verify the registered manifest with `--verify-consent --consent tenant`. Keep writes and JavaScript disabled. Never widen directory consent to recover a failed check.

## Publish a reviewed version

Use the [deployment environment and secret map](deploy.md#stage-the-exact-secret-map). Recheck the selected account, Worker name, configuration path and secret item together. Freeze concurrent changes. Verify the existing deployment, live routes and namespace identities before uploading. Keep any restriction already in force. Do not upload a policy that silently restores old invitations or approvals.

For an existing Worker without a pending Durable Object migration, [qualify the signed archive](deploy.md#qualify-a-signed-archive) for the selected edition and private config. Run from the same checkout. Set `FORMAT=packed` only for an approved expanded M365 policy using that build’s codec. Use `FORMAT=plain` for every other case, including recovery. The read-only check must succeed before upload.

Set `OIDC_WORKER_ID_SHA256` to the [verified Worker ID digest](deploy.md#verify-identity-and-bindings) of the **broker issuing the OIDC assertion**. Reuse its approved `readback.workerIdSHA256` from the same installation when available. For the backend use the Scope Ferry broker’s digest. Keep the fixture’s own `WORKER_ID_SHA256` for its separate activation check. Never derive the expected digest from the secret item.

```sh
"$W" versions upload --dry-run --config "$CFG"
env -i HOME="$HOME" PATH="$PATH" pass show "$ITEM" 2>/dev/null |
  node scripts/worker-secrets.mjs verify "$EDITION" pinned "$FORMAT" "$OIDC_WORKER_ID_SHA256"
node scripts/worker-secrets.mjs upload "$EDITION" pinned "$FORMAT" "$CFG" "$CFG_SHA256" "$ITEM" "$OIDC_WORKER_ID_SHA256"
```

Inspect the returned version ID using [binding verification](deploy.md#verify-identity-and-bindings). Before activation, compare every uploaded module against the signed build. Stop on missing evidence. An ETag identifies provider content but does not by itself prove a local build match. If the result is ambiguous, check versions and deployments before considering another upload.

Set `VERSION` to the reviewed upload ID. Confirm that the active version has not changed. Do not split traffic between policy versions sharing the same authority.

```sh
"$W" versions deploy "$VERSION@100" --config "$CFG"
```

Require one active version at 100%. Repeat the module comparison with the version ID from deployment readback. Stop traffic on any mismatch. [Versions and deployments](https://developers.cloudflare.com/workers/configuration/versions-and-deployments/) handle code and bindings. Check routes and triggers separately. A pending [Durable Object migration](https://developers.cloudflare.com/durable-objects/reference/durable-objects-migrations/) needs an independently reviewed full deploy during closure. Test schema compatibility and recovery first. Never edit applied tags, delete a class to revert code or recreate a Worker to recover its ID.

For the brokers, send a clean request to the protected-resource metadata endpoint through the verified origin to activate the authority. Check the resource, denial cases and current version again. Policy reconciliation happens on authority activation. Uploading a version alone leaves that work pending. A policy change can invalidate outstanding authorizations and require reconnection.

## Rotate storage keys

1. Generate a fresh 32-byte key and unique ID per broker. Add it to the existing `BROKER_KEYS.keys` map, keep all needed decryption keys and set `active` to the new ID. Update the secure item used for both serving and recovery builds. Keep issuer, client ID and resource identity stable because they bind encrypted data to the installation.
2. Publish the reviewed version and activate the authority. [Broker state](../packages/broker/src/state.ts) re-encrypts retained broker records on activation. Microsoft 365 [cursors](../apps/m365/src/cursors.ts), [proposals and receipts](../apps/m365/src/effects.ts) are sealed separately. Keep old keys until dependent data expires or is safely reconciled. Check renewal and receipt access across restart with synthetic accounts.
3. Retire a key only after confirming no serving, recovery or retained data still needs it. Replace the full key ring in the secret binding. Keep the installation closed on decryption failure. For suspected exposure use [containment](recovery.md#containment-and-reopening) immediately. A routine overlap period cannot contain a copied key.

## Close and roll back

1. For a single withdrawal, remove the member or right from the current policy, use a new policy version and activate it. Test denial with previously issued credentials, including refresh. Verify the intended scope of the change across all connections. Restoring an invitation must not restore old grants.
2. For full suspension of trusted code, publish a new policy with empty `tenants` and activate it under controlled ingress. This invalidates **every grant** in that installation. Expect fresh consent after recovery. Verify denial, then detach ingress. If code or identity is suspect, cut ingress first, suspend federation and follow [incident recovery](recovery.md). Never reopen an untrusted service just to activate policy.
3. To reverse a domain switch, detach only the affected Custom Domain, check the resulting records and restore the reviewed original record with its exact target, TTL and proxy mode. Remove the binding from the deployment config too. Check TLS and the old destination independently. A prior destination must meet current access restrictions before receiving traffic. Otherwise keep the hostname offline. DNS caches can temporarily send traffic to either origin.
4. Rebuild the last compatible, reviewed code with **current** keys, restrictions, federation, backend pins and schema. Publish it as a new closed version. A direct version rollback can restore old secrets and policy. Keep the deployed Worker and storage identities. Keep both Ferry identity checks even when reverting the fixture. If current revocations or migration compatibility cannot be established, leave the installation closed and [reconcile offline](recovery.md#dry-review).
5. Prove the closed policy ran before adding invitations. Under restricted access, retry revoked access and refresh credentials, consumed codes and withdrawn choices. Require continued denial after restart and after a new invitation. Test a new authorized connection separately. For an uncertain downstream effect, reconcile at the destination before resuming. Never repeat a write to diagnose a timeout.

## Limit access during an incident

- Freeze new enrollment by halting invitation changes. Existing invitees can still authorize. To stop their access too, withdraw the affected invitations and activate the new policy.
- Remove effectful rights such as `fixture.write` while retaining only reviewed reads. Verify denial before dispatch and confirm the read control still works.
- For a guest isolation failure [suspend programs](#suspend-programs) immediately. Close the installation if selective shutdown cannot be verified.

## Suspend programs

Restrict ingress first. Withdraw `mail.programs` and every enabled topic program right. Remove `LOADER` and both program settings from the private configuration and the secret producer. Publish and activate the restricted version under controlled access. Omission from a secret upload **preserves** previously stored secrets. Never rely on omission or a local config diff.

Inspect the active version’s binding names and types. If `PROGRAMS_VERIFIED` is a Worker secret, explicitly delete it. Wrangler 4.176 creates a version based on the **latest uploaded version**. Freeze writers and confirm the latest upload is exactly the restricted active version before continuing.

```sh
cf --profile "$CF_PROFILE" workers versions list --worker "$WORKER" |
  jq 'map({id,number})'
"$W" versions secret delete PROGRAMS_VERIFIED --config "$CFG"
```

Repeat for `PROGRAMS_MONTHLY_LIMIT` if stored as a secret, checking the expected latest version before each deletion. For plain variables remove them in config and publish without `--keep-vars`. Set `VERSION` to the final reviewed version. Check the modules and all expected bindings again, then require this check to succeed.

```sh
cf --profile "$CF_PROFILE" workers versions get "$VERSION" --worker "$WORKER" |
  jq -e --arg id "$VERSION" '
    .id == $id and (.bindings | type == "array") and
    any(.bindings[]; .name == "BROKER") and
    all(.bindings[]; .name != "LOADER" and .name != "PROGRAMS_VERIFIED"
      and .name != "PROGRAMS_MONTHLY_LIMIT")'
```

If a deletion created an undeployed version, [deploy that version](#publish-a-reviewed-version) at 100% without another upload. Repeat the check against the version ID read back from the active deployment. Confirm the restricted policy ran, program discovery and execution fail, and approved direct reads still work. Never restore an older version containing those settings to reopen access.

## Single-organization operation

One operator may maintain a private installation for **one organization and one invited member**, without external on-call coverage. Name the responsible operator and the authorized contacts for tenant consent, backend access and incident response privately. The same person may fill those roles. Confirm access to suspension and recovery controls before launch. Keep the installation closed if any required role is unavailable during qualification. This option provides no continuous response guarantee.

Pin exactly one tenant and one verified member. Start with only `mail.read` or `fixture.read`, no programs or writes. Require independent qualification for any addition. A tenant-wide Microsoft grant still covers the tenant. Keep every untested host, capability and organization disabled. Before public or multi-organization access, repeat issuer, consent, guest exclusion, isolation, withdrawal, renewal and recovery checks with independent authorized accounts in both tenants. Require tested escalation and coverage for the broader service.

For this limited mode, use the following manual schedule or stricter limits. Record the baseline just before activation, check every 15 minutes for the first hour, then daily while enabled. Restart the observation window after changes. Review [broker counters](security/signals.md), provider errors, live version, effects and cost. If a check is missed, pause expansion and close affected access until coverage resumes.

- Suspend the affected path immediately for one unexpected dispatch, identity crossover, unexplained decryption failure, binding drift or guest escape. Stop dependent work on one unknown effect.
- Investigate three new unexpected exchange failures or three Worker errors in one interval. Suspend affected access if they recur at the next check or renewal cannot be verified.
- At 80% of the approved monthly allowance, review projected consumption and freeze increases. At the limit, stop new metered work. Suspend access earlier if remaining capacity cannot cover the next interval. Manual checks do not enforce an account spending cap.

## Monitor privately

Review provider metrics by Worker and namespace during every rollout and regularly thereafter. Compare requests, failures, CPU, latency, Durable Object duration, storage, row activity and throttling against the prior baseline. Check deployment history, DNS, Worker references and directory trust after administrative changes. Investigate unexpected activity on the private fixture, denied exchanges, repeated refresh failure or rising quota usage. Stop affected access on unexplained changes.

Compare the active Worker, version and traffic split with the approved inventory throughout rollout. Check authentication and refresh failures, disabled operations appearing in discovery, unresolved effects and program reservation pressure independently. Include the recovery build in qualification. A successful metadata request alone proves neither token renewal nor the selected catalog.

Keep invocation logging, request tails and payload capture disabled. Provider metrics cannot explain every application denial. Use controlled synthetic checks for missing signals. Retain only aggregate counts, coarse reasons, random event IDs, version and timestamps for at most 30 days. Exclude user identifiers, query strings, headers, content, assertions and credentials. For the private single-member option, document the responsible operator’s own containment steps and use the manual schedule and thresholds above. External escalation and alert delivery are optional only within that limit. Before broader or public access, require a staffed escalation path, tested alert delivery, numeric thresholds, review interval and observation window. Manual reviews supplement that coverage. A single unexpected dispatch, cross-account result or isolation failure warrants immediate suspension and incident review.

## Cost and capacity

Recheck live rates and the account's existing consumption before launch. The [Workers Paid Standard](https://developers.cloudflare.com/workers/platform/pricing/) minimum is USD 5 per account per month. Monthly allowances are shared. [Durable Object pricing](https://developers.cloudflare.com/durable-objects/platform/pricing/) rounds excess usage to billing units.

| Meter | Included per month | Additional USD |
| --- | ---: | ---: |
| Worker requests | 10 million | 0.30 per million |
| Worker CPU | 30 million ms | 0.02 per million ms |
| Durable Object requests | 1 million | 0.15 per million |
| Durable Object duration | 400,000 GB-s | 12.50 per million GB-s |
| SQLite rows read | 25 billion | 0.001 per million |
| SQLite rows written | 50 million | 1 per million |
| SQLite storage | 5 GB-month | 0.20 per GB-month |

[Dynamic Workers](https://developers.cloudflare.com/dynamic-workers/pricing/) require Paid. Each distinct ID and code combination counts once per day. The first 1,000 creations per month are included, then USD 0.002 each. With the full allowance available, 10,000 distinct creations add USD 18 before other usage. CPU and requests also consume Workers allowances. The default M365 config omits the loader. For separately approved [program execution](programs.md#qualify-a-private-deployment), require deployed synthetic isolation checks before setting `PROGRAMS_VERIFIED` to the exact [interpreter and guest entrypoint verification value](programs.md#qualify-a-private-deployment). Set `PROGRAMS_MONTHLY_LIMIT` to a decimal string from `"1"` to `"1000"`. The SQLite counter covers the whole deployment per UTC month, including failed launches. Allocate the shared ceiling across staging, production and probes. No single deployment enforces the account total. Never change plans or increase limits automatically.

Allocate the remaining account budget across installations before enabling program runs. For example, a budget of 200 additional creations above the shared allowance adds USD 0.40 in creation charges alone. Reduce monthly limits or disable programs if projected costs approach the approved ceiling. A per-authority reservation cannot account for other Workers.

Each broker uses one named authority. Watch for contention and storage growth even below account allowances. The M365 mail transport limits each mailbox to four concurrent requests and a 10,000-request window using minute buckets. Respect provider throttling and retry delays. These checks do not cap total spend. Count failed requests and retries too. Set a private spending ceiling and review threshold. Reduce invitations, narrow enabled rights or suspend access before exhaustion. Use reviewed edge rate limits and CPU limits where available. Test that authorization callbacks, revocation and recovery still work under those controls.
