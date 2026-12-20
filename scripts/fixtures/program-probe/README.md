# Disposable Dynamic Worker probe

This fixture tests the [program loader](../../../apps/m365/src/loader.ts) against one synthetic page. It accepts no code, account, query, body or operation from a caller. It needs no provider tenant, identity binding or credentials. Keep application programs off until the remaining [qualification checks](../../../docs/programs.md) pass.

## Verify offline

Run from the repository root with the locked dependencies on Node 26.

```sh
node --test scripts/fixtures/program-probe/index.test.mjs
node_modules/.bin/wrangler deploy --dry-run --name closed-local-check --config scripts/fixtures/program-probe/wrangler.example.jsonc --outdir "$PWD/dist/program-probe"
```

Local workerd can complete both CPU calculations. The local test expects this behavior. A local pass cannot qualify deployed CPU limits.

## Run once through a private service binding

Use a separately approved disposable Worker and a trusted caller in the same account. Do not add a route, preview, public endpoint, tail, traces, request logging or production binding. The optional [private Workflow caller](caller/README.md) requires separate approval and restricted Workflow start permissions. A deployment alone cannot run it. If no approved private caller can make the request and return the booleans, leave it undeployed. A cron trigger alone cannot return the report.

1. Copy [the template](wrangler.example.jsonc) to an ignored private directory. Resolve `main` relative to the copy, pointing to this fixture's `index.ts`. Set a unique disposable Worker name and `vars.PROBE_ORIGIN` to one exact HTTPS origin without a trailing slash. A private service binding can use `https://fixture.invalid` as the request origin. Preserve the compatibility flags, Loader, SQLite class and migration.
2. Generate 32 cryptographically random bytes and encode as 64 lowercase hexadecimal characters. Give the trusted caller this single-use capability through a private secret channel. Store only the lowercase hex SHA-256 digest of the **ASCII characters** as the probe's native `PROBE_SHA256` secret. Use a protected secret input channel. Keep both values out of arguments, files and logs. The same-script object shares the Worker's bindings. The outer handler verifies the bearer and passes only that string to the designated object by private RPC. The object independently verifies its ID and the bearer before admission. No guest receives either value.
3. Deploy only the approved closed configuration. Verify the private target and binding before invoking it. Use the caller's dedicated service binding to issue one empty POST to the configured origin plus `/probe` with `Authorization: Bearer <capability>`. Omit the Origin header, redirects and retries. No public DNS request is needed.
4. Record only the status and booleans. A 404 means the gate rejected the request. SQLite commits the sole admission before any launch. A replay returns 409. Treat a 503, a lost response or any incomplete check as unqualified. Never reset or replay the authority. Remove the temporary service binding, disposable Worker, object storage and verifier under the approved cleanup procedure.

## Limits and interpretation

The suite can call native `load()` at most seven times, including failures. Six calls use the application loader, each with a five-second host deadline, 50 ms guest CPU and ten subrequests. One additional launch reuses the application's exact CPU test modules, flags and limits in a fresh isolate. It calls the same RPC entrypoint directly with a 2.5-second deadline. No unbounded loops run.

- `disabled` checks the missing Loader, missing or false verification and zero allowance. `first` and `second` check fresh globals, explicit denial of a fixed fetch to a reserved invalid domain, blocked dynamic code generation and absence of console, caches, environment and process globals.
- `cancellation` and `deadline` require the first synthetic read to start within 200 ms, a successful direct read while the guest is active, an aborted signal and no second read. The guest waits 400 ms or 5,300 ms before retrying. Cancellation must finish before 400 ms and the deadline between 4,900 and 5,300 ms. Each observation continues for 700 ms after rejection.
- Both CPU checks run exactly 64 million bounded integer iterations unless stopped. `appRejectedEarly` only reports that the application rejected in under 2.5 seconds. The application hides the cause. Qualification also requires `cpuEnforced`, a CPU-specific native RPC rejection in under 2.5 seconds. Generic errors and timeouts never establish this. `cpuCompleted` records the expected final integer. If both native booleans are false, the outcome is inconclusive.
- `recovery` checks a fresh guest read after the limits. `attempts` requires exactly seven launches attempted and `reads` requires exactly three guest reads, each with a live cancellation signal on arrival and an aborted signal after cleanup. Direct checks run separately.

Require HTTP 200 and every boolean true **except** `cpuCompleted`, which must be false. The probe does not test live client disconnection, provider permissions, billing, erasure or platform log retention.
