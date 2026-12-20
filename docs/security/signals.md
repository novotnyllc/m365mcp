# Inspect broker counters

Use the same procedure separately for each installation. Keep invocation logs, request tails and payload capture off. No public route or application credential can read these counters.

1. Verify the Cloudflare account, deployment and Worker. Use an existing authorized operator with at least Editor access to that Worker. [Durable Objects Data Studio](https://developers.cloudflare.com/durable-objects/observability/data-studio/) can also modify production data. Its queries are audited and billable.
2. In **Durable Objects**, select the deployed SQLite namespace bound as `BROKER`. Confirm the class is `M365Broker` for M365 or `ScopeFerryAuthority` for Scope Ferry. Open **Data Studio**, choose the unique name `authority` and open **Query**. Do not browse other tables or export the object.
3. Run just this statement. Compare totals before and after an approved synthetic check within one UTC day. An unbound ordinary OAuth callback should increase `callback_binding` and produce no Entra exchange. Keep only aggregate differences in private review notes.

```sql
SELECT date(utc_day * 86400, 'unixepoch') AS day_utc, reason, total
FROM broker_signals
WHERE utc_day BETWEEN unixepoch() / 86400 - 6 AND unixepoch() / 86400
ORDER BY utc_day DESC, reason;
```

## Interpret changes

| Reason | What increments the total |
| --- | --- |
| `callback_binding` | A user callback fails before proving its bound transaction, or local code proof fails. Includes missing, expired or displaced codes. |
| `identity` | Entra identity verification fails, including key resolution, membership, invitation, nonce or account continuity. |
| `worker_identity` | Local verification rejects the Worker assertion before a token request. |
| `code_reuse`, `refresh_reuse` | An already redeemed proof or spent refresh token is presented again. Confirm cutoff with synthetic credentials. |
| `stale` | A freshness check fails, including unknown credentials, expiry, policy drift or a changed grant. |
| `replacement` | A predecessor check fails or a winning replacement invalidates another live code. A later attempt to use the displaced code counts as a failed code proof. |
| `decrypt` | Opening a sealed broker record fails during a request. Investigate key configuration and storage integrity. |
| `admission` | The pending record limit or public allowance is exhausted. |
| `upstream`, `timeout` | Assertion retrieval or the Entra token exchange fails, including provider rejections, unusable credentials and explicit timeouts. |
| `scope` | Returned delegated scope evidence fails the reviewed scope checks. |
| `renewed` | An upstream renewal passes the live checks and commits locally. Several waiting calls can share a renewal. |
| `backend_denied` | Scope Ferry rejects an operation or arguments at the local route check before forwarding. |
| `backend_failure` | Scope Ferry cannot obtain a usable Worker assertion, the private binding fails or the backend returns an unacceptable status or reply. |

Totals reflect individual checks. Several checks can fail in a single request. Treat changes as leads for the [recovery drills](../recovery.md). Use provider metrics for startup failures and outages. A missing row or unchanged total cannot prove success. Storage errors, interruption, failed object activation and UTC rollover can lose observations. If a required signal cannot be verified, keep the affected path closed.

## Limits

The broker keeps today's counters and six previous UTC days. Each reason saturates at 1,024 per day. A saturated total is a lower bound. The fixed [reason list](../../packages/broker/src/signals.ts) includes reserved application counters. Each reason uses at most seven rows and 1,024 aggregate upserts per UTC day, with no new keys for repeated events. Across 25 reasons that limits each installation to 175 rows and 25,600 successful counter upserts per UTC day. Cleanup runs on activation and the shared alarm. The query excludes expired days even if cleanup is delayed. Cloudflare [point-in-time recovery](https://developers.cloudflare.com/durable-objects/api/sqlite-storage-api/) can retain earlier database states separately.

The cap covers counter updates. Inspection, cleanup, alarms, restarts, requests, reads and CPU still consume resources. Apply [deployment cost controls](../operations.md) independently. See [synthetic counter tests](../../packages/broker/test/signals.test.mjs) and [local Worker inspection](../../scripts/test/signals.test.mjs).
