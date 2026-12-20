# Disposable Dynamic Worker probe

This fixture tests the [program loader](../../../apps/m365/src/loader.ts) against one synthetic page. It accepts no code, account, query, body or operation from a caller. It needs no provider tenant, identity binding or credentials. Keep application programs off until the remaining [qualification checks](../../../docs/programs.md) pass.

## Verify offline

Run from the repository root with the locked dependencies on Node 26.

```sh
node scripts/guest.mjs
node --test scripts/fixtures/program-probe/index.test.mjs scripts/fixtures/program-probe/caller/index.test.mjs
node_modules/.bin/wrangler deploy --dry-run --name closed-local-check --config scripts/fixtures/program-probe/wrangler.example.jsonc --outdir "$PWD/dist/program-probe"
```

The first command builds the trusted entrypoint and metered interpreter for Wrangler. The tests assemble the same assets in memory and require the interpreter budget to stop both finite workloads in local workerd. A local pass cannot qualify deployed isolation or native CPU enforcement.

## Run once through a private service binding

Use a fresh, separately approved disposable Worker and a trusted caller in the same account. The [optional Workflow caller](caller/README.md) needs its own approved disposable deployment and restricted Workflow start permissions. Do not add a route, preview, public endpoint, tail, traces, request logging or production binding. Deploying the probe alone cannot run it. If no approved private caller can make the request and return the booleans, leave it undeployed. A cron trigger alone cannot return the report.

1. Copy [the template](wrangler.example.jsonc) to an ignored private directory. Resolve `main` relative to the copy, pointing to this fixture's `index.ts`. Set a unique disposable Worker name and `vars.PROBE_ORIGIN` to one exact HTTPS origin without a trailing slash. A private service binding can use `https://fixture.invalid` as the request origin. Preserve the compatibility flags, Loader, SQLite class and migration.
2. Generate 32 cryptographically random bytes and encode as 64 lowercase hexadecimal characters. Give the trusted caller this single-use capability through a private secret channel. Store only the lowercase hex SHA-256 digest of the **ASCII characters** as the probe's native `PROBE_SHA256` secret. Use a protected secret input channel. Keep both values out of arguments, files and logs. The same-script object shares the Worker's bindings. The outer handler verifies the bearer and passes only that string to the designated object by private RPC. The object independently verifies its ID and the bearer before admission. No guest receives either value.
3. Deploy only the approved closed configuration. Verify the private target and binding before invoking it. Use the caller's dedicated service binding to issue one empty POST to the configured origin plus `/probe` with `Authorization: Bearer <capability>`. Omit the Origin header, redirects and retries. No public DNS request is needed.
4. Record only the status and booleans. A 404 means the gate rejected the request. SQLite commits the sole admission before any launch. A replay returns 409. Treat a 503, a lost response or any incomplete check as unqualified. Never reset or replay the authority. Remove the temporary service binding, disposable Worker, object storage and verifier under the approved cleanup procedure.

## Limits and interpretation

All seven attempts use the application loader. Every launch gets one new Dynamic Worker, null egress, a five-second host deadline and requested native limits of 50 ms CPU and ten subrequests on both code and entrypoint. [Cloudflare allows some CPU overruns](https://developers.cloudflare.com/workers/platform/limits/#cpu-time). The native limit alone did not reliably stop a prior finite synthetic workload. This probe qualifies the independent interpreter budget. It cannot establish an exact native CPU cutoff.

[The build](../../meter-quickjs.mjs) checks SHA-256 digests of both the pinned QuickJS binary and the metered output. It inserts a nonrenewable 24,000,000-unit counter in WebAssembly. Each function entry, loop iteration and metered block continuation prepays work. Bulk memory operations also pay per byte. A debit below zero traps. Metering includes interpreter initialization, parsing, built-ins, asynchronous resumes, serialization and normal cleanup. Native startup and host JavaScript are outside the counter. Units are specific to this build and cannot be converted to CPU milliseconds. Each invocation gets 16 MiB fixed linear memory, a 4 MiB QuickJS heap, a 128 KiB QuickJS stack, at most 1,024 host date helper calls and 256 job or bridge turns. Source enters QuickJS as a string. The Worker executes only trusted modules.

- `disabled` checks the missing Loader, missing or stale verification and zero allowance. `first` and `second` each add the same fixed trusted wrapper around the application guest. They check fresh native Worker and interpreter globals, an empty Worker environment and the absence of fetch, WebAssembly, dynamic code generation, console, caches, environment and process globals in QuickJS. Each launch rejects any setting other than null egress. The closed fixture makes no network request. The [local test](../../../apps/m365/test/isolation.test.mjs) checks native fetch denial with an intercepted reserved address. Deployed egress denial still requires a separate approved control.
- `cancellation` and `deadline` require the first synthetic read to start within 200 ms, a successful direct read while the guest is active, an aborted signal and no second read. The fixture delays that first reply for 400 ms or 5,300 ms. Cancellation must finish before 400 ms and the deadline between 4,900 and 5,300 ms. Observation continues for 700 ms after rejection.
- `fuel` requires a trap while summing up to 20,000 integers. `asyncFuel` sums up to 6,000 integers on each side of a read and requires exactly one read. Both programs attempt to catch failures and continue with another read. Only a negative counter in the trusted Worker before the deadline qualifies. A timeout, generic error, result or thrown guest string cannot qualify. `fuelTimely` additionally requires both traps to arrive in less than 2.5 seconds each.
- `control` requires a new guest to sum 6,000 integers to 17,997,000. `recovery` requires its single complete read. Across all scenarios the fixed calculations total at most 38,000 loop iterations. `attempts` requires seven launches, including failures. `reads` requires four guest reads, each with a live signal on arrival and an aborted signal after cleanup. Direct checks run separately.

Require HTTP 200 and every boolean true. The probe does not test live client disconnection, provider permissions, billing, erasure or platform log retention.
