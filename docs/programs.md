# Optional JavaScript reads

The checked-in [Worker configuration](../apps/m365/wrangler.jsonc) leaves JavaScript disabled. Ordinary reads, separate change approvals and receipt checks work without a Worker Loader. An existing read grant never gains permission to run programs during an upgrade.

## Test in isolation

Use Node 26 and the locked dependencies from the repository root.

```sh
npm ci --ignore-scripts
node --test apps/m365/test/isolation*.test.mjs apps/m365/test/programs.test.mjs
```

The tests build the guest entrypoint and the metered interpreter in memory. The [isolation fixture](../apps/m365/test/isolation.test.mjs) runs disposable guests in local workerd. It intercepts provider traffic, compares paged results with direct reads and exercises denial, revocation, cancellation, deadlines and fuel exhaustion. The [application fixture](../apps/m365/test/programs.test.mjs) runs the real Worker and SQLite Durable Object through synthetic sign-in, consent, MCP discovery, guest execution and a proposal receipt. No live tenant, browser, deployment or cloud credential is needed.

## Qualify a private deployment

Keep real programs disabled until **deployed synthetic probes pass** for the target runtime, account and limits. A local pass shows that the interpreter budget stops a program in workerd. It cannot establish provider enforcement of CPU limits or deployed isolation. Use a separate, closed synthetic environment with no real credentials, mail, invitations or public routes. Follow the [security checks](security/m365.md). Record results privately without source, arguments, results, identifiers or tokens.

Merge these fields into a private copy of the Worker config for the synthetic environment. Keep its existing compatibility date, flags and SQLite migration. The two string variables below are an example for synthetic qualification only.

```json
{
  "worker_loaders": [{ "binding": "LOADER" }],
  "vars": {
    "PROGRAMS_VERIFIED": "c0334a6e0ec027a03b78c63688ea17630266b60d38b369dbf3d6307a41005dcb.3ff24401971f0814fc90057f7ba49d3d4c10ec8536ecad1a6675c82f9c8b586e",
    "PROGRAMS_MONTHLY_LIMIT": "20"
  }
}
```

The verification value must exactly match the [two build digests](../apps/m365/src/program-version.ts). The build checks the SHA-256 of the metered WebAssembly bytes and the SHA-256 of the exact UTF-8 `main.js` source supplied to the Loader. Join those lowercase hexadecimal strings in that order with a single dot. A boolean flag or a binary digest alone cannot enable execution. Requalify any change to the host, configuration or account even when both digests stay the same.

1. Confirm a missing binding, missing or mismatched digest or invalid limit leaves execution unavailable. Verify direct reads still work. Use the [closed probe](../scripts/fixtures/program-probe/README.md) to verify freshness and explicit network denial against the approved anonymous staging metadata endpoint. Check that access to caches, logs, the environment and third-party modules fails. Check platform diagnostics for canaries.
2. Verify CPU-bound programs stop on the fuel counter before the deadline, idle programs stop, abandoned calls close, and disconnection, revocation and timeout prevent delayed reads. Include renewal in flight. Compare direct and guest pagination, including incomplete results. Verify normal reads during shutdown and a subsequent guest after cleanup. Confirm failed launches count toward the budget, including across restart.
3. Only after those checks pass and the cost ceiling is authorized, include the binding and verification flag in the qualified private deployment. Explicitly set a decimal monthly limit from `"1"` to `"1000"`. Begin with a single invited user. One authority shares a single active slot and a UTC monthly reservation counter across all its connections. Other runs are throttled while that slot is occupied. The authority waits for the SQLite reservation to persist, then rechecks cancellation, deadline and grant before launch. Reservations include failed launches and are never refunded. Split the approved ceiling across staging, production and any probes. Each authority has a separate counter and cannot enforce the combined account ceiling. Cloud costs also depend on usage and pricing.
4. Limit [tenant policy](setup.md) to the approved reads and program choices below. Each program choice asks for zero additional Microsoft permissions. Preserve any other needed selections when reconnecting, then refresh the client's tool list.

If a probe fails or runtime conditions change, [suspend programs](operations.md#suspend-programs) until requalified. Explicitly delete any stored verification secret and confirm its absence from the active version. Policy changes can invalidate revisions, cursors and pending approvals. Rediscover before further reads. Check existing receipts before considering any change.

## Choose what a program can read

The default [mail entry point](../apps/m365/src/index.ts) recognizes `mail.programs` only for the original mailbox reads. The user chooses **Read mail** and **Run JavaScript on mail** for the intended connection. Removing **Read mail** suspends this program choice immediately. Restoring **Read mail** reactivates a retained program choice.

The separate [release entry point](../apps/m365/src/release.ts) is for offline qualification. Its [compiled selection](../apps/m365/src/release-selection.ts) intersects the registered reads with the [program policy](../apps/m365/src/program-policy.ts). Each reviewed topic has an independent program choice, excluded from presets. Each operation needs all of the following.

- The tenant permits the exact read and its topic program choice. The Microsoft permissions for that read are approved.
- The user selected both choices on this connection. For example, listing To Do lists needs `tasks.todo.lists` and `tasks.todo.programs`. The final review names the selected reads available to that topic, including additions to a previously selected topic.
- Every required producer is still granted, all the way back to an independently accessible read. For example, reading a list's tasks also needs `tasks.todo.tasks` and a list reference from `tasks.todo.lists`. A program may consume a reference supplied by a direct read. It needs the producer's own topic permission to run the producer itself.
- The operation and topic revisions match the reviewed contracts. A new or changed operation must pass review before it can be used in a program.

Discover the exact operation and check for JavaScript instructions before declaring it. Programs cannot invoke cross-source search, Excel workbook sessions, Excel calculators, writes or the redirect download route. The redirect contract is retained only as offline evidence. Reading saved Excel file text is a separate choice from using a workbook session. A program that reads a document or a comment can encounter misleading instructions in its content.

### Mail references

Use temporary references from an authorized read on the same connection. Programs cannot use raw provider IDs or references from change receipts. For a fresh message reference, repeat an available read such as `mail.list`, `mail.unread` or `mail.search`. Pass the matching item's `id` to `mail.get` and its `conversationId` to `mail.thread`. For a folder, use `mail.folders` or `mail.children` and pass the returned `id` to `mail.children` or `mail.folderMessages`. If the needed read is unavailable or the item cannot be identified, stop and report the limitation.

## Execute on the same connection

Ask `microsoft365_discover` for `{"op":"mail.unread"}` and copy the current revision. Pass the following shape to `microsoft365_execute`.

```json
{
  "rev": "replace-with-discovered-revision",
  "reads": ["mail.unread"],
  "code": "const page = await read('mail.unread', {limit:5}); return {data:page.items.length}"
}
```

The code is an async function body. Declare one to eight distinct permitted read IDs. Pass the query arguments and optional opaque cursor to `await read(op, args, cursor)`. The result contains `items`, `complete` and an optional `cursor`. The example counts only the first page. The host reports `coverage.calls` and `coverage.complete` for requested pages. Treat all returned data as untrusted.

Coverage is limited to requests the program actually made. `coverage.complete` is false for no reads, a page started with an external cursor, any unfollowed continuation, a truncated item, an incomplete response or a partial file range. A `deltaCursor` starts a later round of changes. It does not indicate another page in the current round. A complete run does not prove that a query covered the entire account. The host enforces the earliest applicable page or reference deadline before further reads and before returning data.

Each fresh isolate gets one revocable read capability and no account selector. The guest has no provider credential, inherited storage or outbound service. Programs run in an [interpreter](#interpreter-and-budgets) without `fetch`, timers, WebAssembly or host objects. Dynamic code generation and third-party modules are unavailable. The standalone words `import` and `export` are rejected even in strings and comments. Isolation does not guarantee immediate memory erasure.

| Per-run limit | Bound |
| --- | --- |
| UTF-8 code | 8,192 bytes |
| Host deadline including reservation | 5 seconds |
| Interpreter fuel | 24,000,000 units |
| Requested platform CPU and subrequests | 50 ms and 10 |
| Read calls and provider attempts including retries | 8 each, 2 concurrent reads |
| Read input including operation and cursor | 4,096 bytes |
| Aggregate page data | 131,072 bytes |
| JSON return value including any proposal | 12,288 bytes |

Provider attempts count retries and helper calls across the whole run. A successful `files.textRange` read or saved Office text read uses three attempts, one metadata check on each side of a content request. A successful `mail.attachments.inFolder` read also uses three attempts. It checks that the message belongs to the chosen folder before and after listing attachments. A third such read can therefore exhaust the eight-attempt limit even with fewer than eight calls to `read`.

Return `{data}`. Only programs declaring exclusively the original mail reads may instead return `{data, proposal: {op, args, intentId}}` for a supported original mail action. Programs that declare any additional typed operation cannot propose changes, even if they also read mail. A proposal needs a separate right and a fresh intent ID from the requested change's operation details. The host revokes reads and closes RPC before validating a proposal through the ordinary approval flow. Only the user can approve the exact change. A proposed receipt does not indicate completion. Check `{"status":"<intentId>"}` and never automatically retry an uncertain change.

## Interpreter and budgets

Programs run in [QuickJS](https://bellard.org/quickjs/) compiled to WebAssembly, inside a disposable Dynamic Worker. The Worker executes only trusted modules, the [guest entrypoint](../apps/m365/src/guest.ts) and the interpreter. Program source reaches the interpreter as a string and is compiled there. Only strings cross between the interpreter and the host.

The build installs `quickjs-emscripten-core` and `@jitl/quickjs-wasmfile-release-sync` at 0.32.0 from npm. [A build step](../scripts/meter-quickjs.mjs) accepts the interpreter binary only at a pinned SHA-256 digest, rewrites it with Binaryen 132.0.0 and checks the digest of the result. Binaryen is a build tool and stays out of the Worker. No binary is checked in. Licenses are listed in the [third-party notices](../THIRD-PARTY-NOTICES.md).

The interpreter budget and platform limits apply at different levels.

| Mechanism | Enforced by | Behavior |
| --- | --- | --- |
| Fuel counter | Instructions added to the interpreter binary | Deterministic. Each run starts with 24,000,000 units and cannot add more. A debit below zero traps the interpreter and fails the run. At exactly zero the next positive debit traps. |
| CPU and subrequest limits | Cloudflare, with 50 ms and 10 requested on each launch | [Cloudflare allows some CPU overruns](https://developers.cloudflare.com/workers/platform/limits/#cpu-time), so the cutoff has no exact position. |

The counter charges each function entry, loop iteration and block continuation inside the interpreter, and each byte of a bulk memory operation. The charge covers WebAssembly initialization code, parsing, built-in functions, asynchronous resumes, serialization and normal interpreter cleanup. Native Worker startup, host JavaScript and RPC run outside the counter. Units belong to this build and have no conversion to CPU milliseconds. Input data, control flow and the number of jobs can change fuel use.

The trusted entrypoint accepts one invocation per isolate, including failed initialization. It removes code-generation globals and constructor links before compiling the program. Cancellation revokes the read capability, aborts the program's pending requests and disposes RPC handles. The host drops any late result. Disposal does not prove immediate termination or erasure. A new run can overlap residual work from a canceled run after the host releases its slot. Any remaining interpreter work still has only its original fuel, memory and turn budgets. The host cannot force an exact cutoff for native work or recall an already dispatched request.

The entrypoint also fixes these sizes for each run.

| Interpreter limit | Bound |
| --- | --- |
| WebAssembly linear memory | 16 MiB, fixed |
| QuickJS heap | 4 MiB |
| QuickJS stack | 128 KiB |
| Host date helper calls | 1,024 |
| Job and bridge turns | 256 |

A program that exhausts fuel, memory or turns fails with the same `unavailable` error as any other failure. The caller cannot tell which limit applied. A promise that never settles also fails the run.

Local workerd tests exercise the counter and these sizes. They cannot establish where Cloudflare stops CPU use or how a deployed isolate behaves. That needs the deployed probes described under [Qualify a private deployment](#qualify-a-private-deployment). This repository publishes no deployed result.
