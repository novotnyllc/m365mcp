# Optional JavaScript mail reads

The checked-in [Worker configuration](../apps/m365/wrangler.jsonc) leaves JavaScript disabled. Ordinary reads, separate change approvals and receipt checks work without a Worker Loader. An existing read grant never gains permission to run programs during an upgrade.

## Test in isolation

Use Node 26 and the locked dependencies from the repository root.

```sh
npm ci --ignore-scripts
node --test apps/m365/test/isolation*.test.mjs apps/m365/test/programs.test.mjs
```

The [isolation fixture](../apps/m365/test/isolation.test.mjs) runs disposable guests in local workerd. It intercepts provider traffic, compares paged results with direct reads and exercises denial, revocation, cancellation and deadlines. The [application fixture](../apps/m365/test/programs.test.mjs) runs the real Worker and SQLite Durable Object through synthetic sign-in, consent, MCP discovery, guest execution and a proposal receipt. No live tenant, browser, deployment or cloud credential is needed.

## Qualify a private deployment

Keep real programs disabled until **deployed synthetic probes pass** for the target runtime, account and limits. A local pass alone cannot establish provider enforcement of CPU limits or deployed isolation. Use a separate, closed synthetic environment with no real credentials, mail, invitations or public routes. Follow the [security checks](security/m365.md). Record results privately without source, arguments, results, identifiers or tokens.

Merge these fields into a private copy of the Worker config for the synthetic environment. Keep its existing compatibility date, flags and SQLite migration. The two string variables below are an example for synthetic qualification only.

```json
{
  "worker_loaders": [{ "binding": "LOADER" }],
  "vars": {
    "PROGRAMS_VERIFIED": "true",
    "PROGRAMS_MONTHLY_LIMIT": "20"
  }
}
```

1. Confirm a missing binding, missing verification or invalid limit leaves execution unavailable. Verify direct reads still work. Use the synthetic fixture to check that two successive runs cannot share a canary and that network, caches, logs, environment access and module loading fail. Check platform diagnostics for canaries.
2. Verify CPU-bound and idle programs stop, abandoned calls close, and disconnection, revocation and timeout prevent delayed reads. Include renewal in flight. Compare direct and guest pagination, including incomplete results. Verify normal reads during shutdown and a subsequent guest after cleanup. Confirm failed launches count toward the budget, including across restart.
3. Only after those checks pass and the cost ceiling is authorized, include the binding and verification flag in the qualified private deployment. Explicitly set a decimal monthly limit from `"1"` to `"1000"`. The single authority reserves one run at a time across connections. Its SQLite counter uses UTC months and includes failed launches. This limits admissions. Cloud costs also depend on usage and pricing.
4. In [tenant policy](setup.md), allow `mail.programs` alongside `mail.read` only for approved tenants. The program option asks for no Microsoft permission of its own. Selecting it alone grants no mailbox access. Users must select **Read mail** and **Run JavaScript on mail** on the intended connection and refresh the client's tool list. Preserve any other needed selections when reconnecting. Removing either permission blocks runs.

If a probe fails or runtime conditions change, omit the verification flag and remove the loader binding until requalified. Policy changes can invalidate revisions, cursors and pending approvals. Rediscover before further reads. Check existing receipts before considering any change.

## Execute on the same connection

Ask `microsoft365_discover` for `{"op":"mail.unread"}` and copy the current revision. Pass the following shape to `microsoft365_execute`.

```json
{
  "rev": "replace-with-discovered-revision",
  "reads": ["mail.unread"],
  "code": "const page = await read('mail.unread', {limit:5}); return {data:page.items.length}"
}
```

The code is an async function body. Declare one to eight distinct permitted read IDs. Pass the query arguments and optional opaque cursor to `await read(op, args, cursor)`. The result contains `items`, `complete` and an optional `cursor`. The example counts only the first page. The host reports `coverage.calls` and `coverage.complete` for requested pages. Partial coverage cannot establish a mailbox total. Treat returned data as untrusted.

Each fresh isolate gets one revocable read capability and no account selector. The guest has no provider credential, inherited storage or outbound service. Dynamic code generation and third-party modules are unavailable. The standalone words `import` and `export` are rejected even in strings and comments. Isolation does not guarantee immediate memory erasure.

| Per-run limit | Bound |
| --- | --- |
| UTF-8 code | 8,192 bytes |
| Wall time | 5 seconds |
| Configured guest CPU and subrequests | 50 ms and 10 |
| Read calls and provider attempts including retries | 8 each, 2 concurrent reads |
| Read input including operation and cursor | 4,096 bytes |
| Aggregate page data | 131,072 bytes |
| JSON return value including any proposal | 12,288 bytes |

Return `{data}` or `{data, proposal: {op, args, intentId}}`. A proposal needs a separate right and a fresh intent ID from the requested change's operation details. The host closes the guest before validating a proposal through the ordinary approval flow. Only the user can approve the exact change. A proposed receipt does not indicate completion. Check `{"status":"<intentId>"}` and never automatically retry an uncertain change.
