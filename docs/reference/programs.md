# Optional JavaScript reads

A build can let a client run a short JavaScript program that makes several Graph GET requests and returns a summary. The default build contains none of it, and it should stay out of production unless an operator has qualified it.

## Behavior

Pass `{"code": "..."}` to `microsoft365_execute`. The code is the body of an async function.

```json
{"code": "const r = await read({path: '/v1.0/me/messages', query: {$top: 5, $select: 'subject'}}); return {data: r.body.value.length}"}
```

- `read({path, query?, headers?})` sends one GET through the same path as `microsoft365_execute` and returns `{status, headers, body}`.
- Programs cannot write. Only GET is available.
- The program returns `{data}`.
- The program runs in QuickJS compiled to WebAssembly inside a disposable Worker. It has no network, storage, timers or token.

| Limit | Bound |
| --- | --- |
| Read calls | 8 in total, 2 at a time |
| Input to each read | 4 KiB |
| Replies in total | 128 KiB |
| Returned result | 12 KiB |
| Runs each month | A configured ceiling from 1 to 1,000 |

The interpreter has a fixed instruction budget and fixed memory, and each run has a wall-clock deadline. Cloudflare's own CPU limit is separate and has no exact cutoff. A program that exceeds a limit fails without saying which one.

A program can read anything the connection's scopes allow, so returned data can contain misleading instructions.

## Enable

Enabling is a build-time change. The entry point in [apps/m365/src/index.ts](https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/index.ts) must construct the program runner and pass it to the application. The default entry point does not, so the production bundle imports no interpreter or loader code. After that change, run `node scripts/guest.mjs` before `npm run build` to compile the guest and the metered interpreter. The deployment also needs the following.

| Setting | Value |
| --- | --- |
| `worker_loaders` | A binding named `LOADER` |
| `PROGRAMS_VERIFIED` | Exactly the `PROGRAM_SEAL` value in [apps/m365/src/program-version.ts](https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/program-version.ts) for this build |
| `PROGRAMS_MONTHLY_LIMIT` | A decimal string from `1` to `1000` |

Programs stay unavailable unless all three are present and valid. Qualify the deployed runtime with synthetic data first. Local tests cannot show how the deployed platform enforces CPU limits or isolation. Return to the default entry point to remove the feature.

The interpreter build pins the QuickJS binary by SHA-256 digest and adds the instruction counter. Licenses are in the [third-party notices](https://github.com/novotnyllc/m365mcp/blob/main/THIRD-PARTY-NOTICES.md).
