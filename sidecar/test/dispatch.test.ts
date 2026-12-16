import http from "node:http";
import { expect, test, vi } from "vitest";
import { compactFixture, protocol } from "./compact-fixture.ts";
import { client, listen } from "./web.ts";
import { revision } from "../src/catalog.ts";
import { Actions } from "../src/store/actions.ts";
import type { Context, Direct } from "../src/dispatch.ts";
import { directResult, type Row } from "../src/listener.ts";

async function fixture() {
  const calls: { headers: http.IncomingHttpHeaders; id: string; name: string; args: Row; route: string }[] =
    [];
  const state = {
    code: 200,
    data: { value: [{ subject: "test", sender: { emailAddress: { name: "user" } } }] } as Row,
    mode: "normal",
    beforeReply: async () => {},
  };
  const listener = (route: string) =>
    listen(
      http.createServer(async (req, res) => {
        let text = "";
        for await (const part of req) text += part;
        const { id, params } = JSON.parse(text);
        calls.push({ id, headers: req.headers, name: params.name, args: params.arguments, route });
        await state.beforeReply();
        const metadata = state.code === 201 || state.code === 202
          ? { http_status: state.code, response_bytes: state.code === 202 ? 0 : Buffer.byteLength(JSON.stringify(state.data)) }
          : { http_status: state.code, secret: "canary" };
        const result = {
          content: [{ type: "text", text: JSON.stringify(state.data) }],
          _meta: state.code === 429 && state.mode !== "missingCode"
            ? { http_status: 429, error_code: "TooManyRequests" }
            : { ...metadata, ...(state.mode === "errorCode" && { error_code: "TooManyRequests" }) },
          ...(state.mode === "structuredError" && { structuredContent: { error: "failed" } }),
          isError: state.code >= 400 && state.mode !== "success",
        };
        const packet = JSON.stringify({
          jsonrpc: "2.0",
          id: state.mode === "mismatch" ? "other" : id,
          result,
        });
        const stream = state.mode.startsWith("sse");
        res.writeHead(state.mode === "transport" ? 429 : 200, { "content-type": stream ? "text/event-stream" : "application/json" });
        res.end(
          stream ? ("event: message\ndata: " + packet + "\n\n").repeat(state.mode === "sse" ? 1 : 2) : packet,
        );
      }),
    );
  const app = await compactFixture({
    PRESETS: JSON.stringify([
      { name: "Read-Only", origin: await listener("read") },
      { name: "Full Access", origin: await listener("write") },
    ]),
  });
  const execute = (token: string, input: Row, headers: Record<string, string> = {}, meta: Row = {}) =>
    app.rpc(token, "tools/call", { name: "program" in input ? "analyze" : "read", arguments: input, _meta: meta }, headers);
  return { ...app, calls, state, execute };
}
const read = { operation: "list-mail-messages", revision, arguments: {} };
const program = {
  revision,
  requestId: "0123456789abcdef",
  from: "2026-01-01",
  days: 7,
  shape: "daily-v1",
  program: "function analyze(inputs){return {rows:[]}}",
  reads: [
    { operation: "list-mail-messages", arguments: {} },
    { operation: "get-calendar-view", arguments: {} },
  ],
};
const send: Direct = {
  operation: "send-mail",
  revision,
  requestId: "0123456789abcdef",
  arguments: { to: "x@example.invalid", subject: "test", text: "body" },
};

test.each([false, true])(
  "mixed grant reads bind inner RPC and never launch or mutate, modern=%s",
  async (modern) => {
    const { rt, execute, connect, calls } = await fixture();
    const { access_token } = await connect();
    rt.services.analysis = vi.fn();
    const { headers, meta } = protocol(modern, "read");
    const response = await execute(
      access_token,
      read,
      { ...headers, "mcp-name": "read", cookie: "not-for-listener" },
      meta,
    );
    expect(JSON.parse(response.body)).toMatchObject({
      id: 42,
      result: { structuredContent: { data: { value: [{ subject: "test", sender: { emailAddress: { name: "user" } } }] } } },
    });
    expect(response.body).not.toContain("canary");
    expect(calls[0]).toMatchObject({
      name: "list-mail-messages",
      args: { top: 10 },
      route: "write",
      headers: { authorization: "Bearer delegated" },
    });
    expect(calls[0]?.id).not.toBe(42);
    expect(calls[0]?.headers.cookie).toBeUndefined();
    expect(calls[0]?.headers["mcp-name"]).toBeUndefined();
    expect(rt.services.analysis).not.toHaveBeenCalled();
    for (const denied of [
      send,
      { ...read, revision: "old" },
      { ...read, arguments: { expand: "attachments" } },
      { ...read, arguments: { fetchAllPages: true } },
      { ...read, operation: "execute" },
      { ...read, operation: "graph-batch" },
      { ...read, operation: "get-download-url" },
      { ...read, arguments: { skiptoken: "https://graph.microsoft.com/me/messages" } },
      { ...read, confirm: true },
    ])
      expect(JSON.parse((await execute(access_token, denied, headers, meta)).body).result.isError).toBe(true);
    expect(calls).toHaveLength(1);
  },
);
test("safe local continuations never forward URLs or expose capabilities", async () => {
  const { state, connect, calls, execute } = await fixture();
  const { access_token } = await connect();
  state.data = {
    value: [{ id: "message", "@microsoft.graph.downloadUrl": "secret", body: { content: "https://secret" } }],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=AA00",
  };
  const first = await execute(access_token, read);
  expect(first.body).not.toContain("secret");
  const cursor = JSON.parse(first.body).result.structuredContent.nextCursor;
  expect(cursor).toBeTruthy();
  await execute(access_token, { ...read, arguments: { top: 20 }, cursor });
  await execute(access_token, { ...read, cursor });
  expect(calls).toHaveLength(2);
  expect(calls[1]?.args.skiptoken).toBe("AA00");
  expect(
    directResult("list-subscriptions", {
      value: [{ id: "s", clientState: "x", notificationUrl: "y", subject: "z" }],
    }),
  ).toEqual({ value: [{ id: "s" }] });
  expect(
    directResult("get-online-meeting", { id: "m", joinMeetingIdSettings: { passcode: "x" }, body: "secret" }),
  ).toEqual({ id: "m" });
});
test("mail lists stay bounded even when the listener ignores select and returns large bodies", async () => {
  const { state, connect, calls, execute } = await fixture();
  const { access_token } = await connect({ mail: "read" });
  const message = {
    id: "m",
    subject: "Budget",
    from: { emailAddress: { name: "Test", address: "user@example.invalid" } },
    receivedDateTime: "2026-01-02T11:30:00Z",
    isRead: false,
    hasAttachments: true,
    bodyPreview: "Preview".repeat(500),
    body: { contentType: "text", content: "body-canary".repeat(300) },
  };
  state.data = { value: Array.from({ length: 5 }, (_, i) => ({ ...message, id: "m" + i })) };
  const result = await execute(access_token, { ...read, arguments: { top: 5 } });
  expect(calls[0]?.args).toEqual({ top: 5, select: "id,subject,from,sender,receivedDateTime,isRead,hasAttachments,bodyPreview" });
  expect(Buffer.byteLength(result.body)).toBeLessThan(32768);
  expect(result.body).not.toContain("canary");
  const rows = JSON.parse(result.body).result.structuredContent.data.value;
  expect(rows).toHaveLength(5);
  expect(rows[0]).toMatchObject({ id: "m0", subject: message.subject, from: message.from });
  expect(rows[0].bodyPreview).toEqual(message.bodyPreview.slice(0, 254) + "…");
  state.data = message;
  const detail = await execute(access_token, {
    ...read, operation: "get-mail-message", arguments: { messageId: "m" },
  });
  expect(JSON.parse(detail.body).result.structuredContent.data.body).toEqual(message.body);
  expect(calls[1]?.args).toEqual({ messageId: "m" });
});

const query = { queryString: "budget" };
const search = { ...read, operation: "search-files", arguments: query };
const resource = { id: "file", parentReference: { driveId: "drive" } };
const container = {
  hits: [{ resource: { ...resource, "@microsoft.graph.downloadUrl": "canary" } }],
  total: 45,
  moreResultsAvailable: true,
};
async function fileFixture() {
  const app = await fixture();
  const { access_token } = await app.connect({ files: "read" });
  app.state.data = { value: [{ hitsContainers: [{ hits: [], moreResultsAvailable: false }, container] }] };
  async function run(input: Row, token = access_token) {
    const response = await app.execute(token, input);
    expect(response.status).toBe(200);
    return JSON.parse(response.body);
  }
  return { ...app, access_token, run };
}
test("file search advances by the pinned default size while any container has more results", async () => {
  const { state, run, calls } = await fileFixture();
  const first = (await run(search)).result.structuredContent;
  expect(first.more).toBe(true);
  expect(first.nextCursor).toBeTruthy();
  expect(first.data.value[0].hitsContainers[1].hits).toEqual([{ resource }]);
  const second = (await run({ ...search, cursor: first.nextCursor })).result.structuredContent;
  state.data = { value: [{ hitsContainers: [{ ...container, moreResultsAvailable: false }] }] };
  const end = (await run({ ...search, cursor: second.nextCursor })).result.structuredContent;
  expect(calls.map(({ args }) => args.from)).toEqual([undefined, 10, 20]);
  expect(end.more).toBe(false);
  expect(end.nextCursor).toBeUndefined();
});
test("file search binds the continuation to its original grant, query, offset and page size", async () => {
  const { connect, calls, run } = await fileFixture();
  const other = await connect({ files: "read" });
  const cursor = (await run(search)).result.structuredContent.nextCursor;
  const next = { ...search, cursor };
  expect((await run(next, other.access_token)).result.isError).toBe(true);
  for (const args of [{ queryString: "other" }, { ...query, size: 1 }, { ...query, from: 1 }])
    expect((await run({ ...next, arguments: args })).result.isError).toBe(true);
  expect((await run({ ...next, cursor: cursor + "x" })).result.isError).toBe(true);
  expect(calls).toHaveLength(1);
});
test("file search indicates remaining hits at the offset limit and rejects malformed markers", async () => {
  const { state, run, calls, execute, access_token } = await fileFixture();
  const last = { ...search, arguments: { ...query, from: 9995, size: 5 } };
  const cursor = (await run(last)).result.structuredContent.nextCursor;
  const capped = (await run({ ...last, cursor })).result.structuredContent;
  expect(calls.at(-1)?.args).toEqual({ ...query, from: 10000, size: 5 });
  expect(capped.more).toBe(true);
  expect(capped.nextCursor).toBeUndefined();
  state.data = { value: [{ hitsContainers: [{ ...container, moreResultsAvailable: "true" }] }] };
  expect((await execute(access_token, search)).status).toBe(502);
});
test("bounded listener responses, explicit errors and revocation suppress release", async () => {
  const { state, execute, connect, db } = await fixture();
  const { access_token } = await connect();
  state.mode = "sse";
  expect((await execute(access_token, read)).status).toBe(200);
  for (const mode of ["mismatch", "sse-multiple"]) {
    state.mode = mode;
    expect((await execute(access_token, read)).status).toBe(502);
  }
  state.mode = "normal";
  state.data = { subject: "x".repeat(1024 * 1024) };
  expect((await execute(access_token, read)).status).toBe(502);
  state.data = { value: [{ subject: "canary" }] };
  state.code = 429;
  expect((await execute(access_token, read)).status).toBe(429);
  state.code = 200;
  state.beforeReply = async () => {
    for (const row of db.rows.values()) if (row.type === "grant") row.status = "revoked";
  };
  const denied = await execute(access_token, read);
  expect(denied.status).toBe(401);
  expect(denied.body).not.toContain("canary");
});
test("analysis validates every read first, projects UTC dates and flags, reports only trusted stages", async () => {
  const { state, rt, execute, connect, calls } = await fixture();
  const { access_token } = await connect({ mail: "read" });
  const service = (rt.services.analysis = vi.fn(async (ctx) => {
    expect(ctx.session.access).toBeUndefined();
    ctx.progress("fetching");
    state.data = { value: [{ receivedDateTime: "2026-01-01T01:00:00Z", isRead: true, subject: "canary" }] };
    expect(await ctx.snapshot(0)).toEqual({ rows: [{ day: "2026-01-01", isRead: true }], more: false });
    state.data = {
      value: [
        {
          start: { dateTime: "2026-01-02T00:00:00.0000000", timeZone: "UTC" },
          isCancelled: false,
          id: "canary",
        },
      ],
    };
    expect(await ctx.snapshot(1)).toEqual({ rows: [{ day: "2026-01-02", isCancelled: false }], more: false });
    ctx.progress("analyzing");
    return { rows: [] };
  }));
  expect(JSON.parse((await execute(access_token, program)).body).result.isError).toBe(true);
  expect(service).not.toHaveBeenCalled();
  expect(calls).toHaveLength(0);
  const both = await connect();
  const response = await execute(
    both.access_token,
    program,
    { accept: "application/json, text/event-stream" },
    { progressToken: "step" },
  );
  expect(response.body).toContain("notifications/progress");
  expect(response.body).toContain("structuredContent");
  expect(response.body).not.toContain("canary");
  expect(calls.map((call) => call.args)).toEqual([
    {
      top: 100,
      select: "receivedDateTime,isRead",
      filter: "receivedDateTime ge 2026-01-01T00:00:00Z and receivedDateTime lt 2026-01-08T00:00:00.000Z",
    },
    {
      top: 100,
      select: "start,isCancelled",
      startDateTime: "2026-01-01T00:00:00Z",
      endDateTime: "2026-01-08T00:00:00.000Z",
      timezone: "UTC",
    },
  ]);
});
test.each([false, true])("write rechecks grants, isolates effects and never replays a send, modern=%s", async modern => {
  const { state, connect, rpc, calls, db } = await fixture();
  const { access_token } = await connect({ send: "write", mail: "read" });
  let time = Date.now();
  vi.spyOn(Date, "now").mockImplementation(() => time);
  const call = async (name: string, args: object, token = access_token) => {
    time += 1000; // Separate the synthetic calls across storage admission windows.
    const { headers, meta } = protocol(modern, name);
    const result = await rpc(token, "tools/call", { name, arguments: args, _meta: meta }, headers);
    expect(result.status).toBe(200);
    return JSON.parse(result.body);
  };
  const other = { ...send, requestId: "other-request-000" };
  for (const name of ["read", "analyze", "discover"])
    expect((await call(name, send)).result.isError).toBe(true);
  expect((await call("read", { operation: send.operation, arguments: send.arguments, revision })).result.isError).toBe(true);
  expect((await call("write", { ...read, requestId: send.requestId })).result.isError).toBe(true);
  expect((await call("write", send, (await connect({ mail: "read" })).access_token)).result.isError).toBe(true);
  expect(calls).toHaveLength(0);
  state.code = 202;
  state.data = { message: "OK!" };
  const racing = await Promise.all([call("write", send), call("write", send)]);
  expect(racing.some(result => result.result?.structuredContent.status === "accepted")).toBe(true);
  expect(await call("write", send)).toMatchObject({ result: { structuredContent: { status: "accepted" } } });
  expect((await call("write", other)).result.structuredContent.status).toBe("suppressed");
  expect((await call("write", { ...send, arguments: { ...send.arguments, subject: "changed" } })).result.isError).toBe(true);
  expect(calls).toHaveLength(1);
  expect(calls[0]?.headers.authorization).toBe("Bearer delegated");
  expect(calls[0]?.args).toMatchObject({ confirm: true, body: { Message: { subject: "test" } } });
  expect(JSON.stringify([...db.rows.values()])).not.toContain("x@example.invalid");
});

test.each([
  ["calendars", "create-calendar", { name: "Test" }],
  ["tasks", "create-todo-task-list", { displayName: "Test" }],
] as const)("direct %s creation requires a positive listener response", async (group, operation, args) => {
  const { state, connect, rpc, calls } = await fixture();
  const { access_token } = await connect({ [group]: "write" });
  const write = async (requestId: string) => {
    const response = await rpc(access_token, "tools/call", {
      name: "write", arguments: { operation, revision, arguments: args, requestId },
    });
    return JSON.parse(response.body).result.structuredContent;
  };
  state.code = 201;
  state.data = { id: "created" };
  expect(await write("test-request-0000")).toEqual({ status: "completed" });
  expect(calls[0]?.args).toEqual({ confirm: true, body: args });
});

test.each(["mismatch", "errorCode", "structuredError"])("uncertain effects survive refresh and the ordinary duplicate window (%s)", async mode => {
  const { state, connect, rpc, rt, calls, refresh } = await fixture();
  const pair = await connect({ send: "write" });
  const write = async (token: string, requestId: string) => {
    const response = await rpc(token, "tools/call", { name: "write", arguments: { ...send, requestId } });
    return JSON.parse(response.body).result.structuredContent.status;
  };
  state.code = 202;
  state.data = { message: "OK!" };
  state.mode = mode;
  expect(await write(pair.access_token, "test-request-0000")).toBe("unknown");
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 2 * 86400000);
  refresh.mockResolvedValue({ refresh: "new", access: "renewed", expires: Date.now() / 1000 + 3600 });
  const rotated = await rt.grants.rotate(pair.refresh_token, client);
  expect(await write(rotated.access_token, "test-request-0001")).toBe("suppressed");
  expect(await write(rotated.access_token, "test-request-0000")).toBe("unknown");
  expect(calls).toHaveLength(1);
});
test.each(["normal", "mismatch", "missingCode", "transport", "success", "contradiction", "malformed"])(
  "only a confirmed Graph throttle releases a write guard (%s)", async mode => {
    const { state, connect, rpc, calls } = await fixture();
    const { access_token } = await connect({ send: "write" });
    const write = async (requestId: string) => {
      const response = await rpc(access_token, "tools/call", { name: "write", arguments: { ...send, requestId } });
      expect(response.body).not.toContain("canary");
      return JSON.parse(response.body).result.structuredContent.status;
    };
    state.code = 429;
    state.mode = mode;
    state.data = mode === "contradiction" ? { message: "OK!" } : {
      error: "Microsoft Graph API error: 429 Too Many Requests - " +
        (mode === "malformed" ? "{" : JSON.stringify({ error: { code: "TooManyRequests", message: "canary" } })),
    };
    const expected = mode === "normal" ? "rejected" : "unknown";
    expect(await write("first-request-001")).toBe(expected);
    state.mode = "normal";
    state.code = 202;
    state.data = { message: "OK!" };
    expect(await write("first-request-001")).toBe(expected);
    expect(await write("fresh-request-002")).toBe(mode === "normal" ? "accepted" : "suppressed");
    expect(calls).toHaveLength(mode === "normal" ? 2 : 1);
  },
);
test("a concurrent suppressed ID never dispatches even after the original fails before send", async () => {
  const { c, db, rt, connect } = await fixture();
  const session = await rt.grants.session((await connect({ send: "write" })).access_token);
  const actions = new Actions(c, db);
  const context: Context = {
    session, signal: new AbortController().signal, fresh: async () => {}, progress() {}, snapshot: async () => { throw Error(); },
  };
  const sender = vi.fn(async () => {});
  const second = () => actions.execute(context, { ...send, requestId: "suppressed-request" }, async () => sender);
  let concurrent;
  const first = await actions.execute(context, send, async () => {
    concurrent = (await second()).status;
    throw Error("failed pre-dispatch check");
  });
  expect(concurrent).toBe("suppressed");
  expect(first.status).toBe("notSent");
  expect((await second()).status).toBe("suppressed");
  expect(sender).not.toHaveBeenCalled();
});
test.each(["claim", "completion", "revocation"])("lost or revoked %s cannot trigger redispatch", async stage => {
  const { state, connect, rpc, rt, db, calls } = await fixture();
  const { access_token } = await connect({ send: "write" });
  state.code = 202;
  state.data = { message: "OK!" };
  const batch = db.batch.bind(db);
  let saved = 0;
  vi.spyOn(db, "batch").mockImplementation(async (pk, changes) => {
    const committed = await batch(pk, changes);
    if (committed && pk.startsWith("actions:")) {
      saved++;
      if (stage === "revocation" && saved === 1) await rt.grants.revoke(access_token);
      if (stage === "claim" && saved === 1 || stage === "completion" && saved === 2)
        throw Error("lost storage response");
    }
    return committed;
  });
  const write = () => rpc(access_token, "tools/call", { name: "write", arguments: send });
  const first = await write();
  const repeat = await write();
  if (stage === "revocation") {
    expect([first.status, repeat.status]).toEqual([401, 401]);
  } else {
    if (stage === "completion") expect(JSON.parse(first.body).result.structuredContent.status).toBe("unknown");
    else expect(first.status).toBeGreaterThanOrEqual(500);
    expect(JSON.parse(repeat.body).result.structuredContent.status).toBe(stage === "claim" ? "unknown" : "accepted");
  }
  expect(calls).toHaveLength(stage === "completion" ? 1 : 0);
});

test("an upstream 429 blocks remaining analysis reads and no launch receives data", async () => {
  const { rt, execute, connect, calls, state } = await fixture();
  const { access_token } = await connect();
  state.code = 429;
  rt.services.analysis = async (ctx) => {
    await expect(ctx.snapshot(0)).rejects.toMatchObject({ status: 429 });
    await expect(ctx.snapshot(1)).rejects.toMatchObject({ status: 400 });
    return { status: "failed" };
  };
  await execute(access_token, program);
  expect(calls).toHaveLength(1);
});
test("a stale replica cannot establish freshness using prior positive reads", async () => {
  const { execute, connect, calls, db, rt } = await fixture();
  const { access_token } = await connect();
  await rt.grants.session(access_token);
  const readStale = db.read.bind(db);
  const stale = structuredClone([...db.rows.values()].find((d) => d.type === "grant")!);
  vi.spyOn(db, "read").mockImplementation(async (pk, id) => (id === "grant" ? stale : readStale(pk, id)));
  for (const row of db.rows.values())
    if (row.type === "grant") {
      row.status = "revoked";
      row._etag = "new";
    }
  expect((await execute(access_token, read)).status).toBe(503);
  expect(calls).toHaveLength(0);
});

test.each(["admission", "pre-dispatch", "final"])(
  "one deadline bounds a stalled %s grant check and suppresses late results",
  async (stage) => {
    const { rt, state, calls, connect, execute } = await fixture();
    const { access_token } = await connect();
    state.data = { value: [{ subject: "private-canary" }] };
    const stalled = Promise.withResolvers<void>();
    const entered = Promise.withResolvers<void>();
    let reads = 0;
    const original = rt.grants.authoritative.bind(rt.grants);
    const pause = async () => {
      entered.resolve();
      await stalled.promise;
    };
    const initial = rt.grants.session.bind(rt.grants);
    vi.spyOn(rt.grants, "session").mockImplementation(async (...args) => {
      const value = await initial(...args);
      if (stage === "admission") await pause();
      return value;
    });
    vi.spyOn(rt.grants, "authoritative").mockImplementation(async (raw) => {
      const value = await original(raw);
      if (++reads === (stage === "final" ? 3 : 2)) await pause();
      return value;
    });
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const pending = execute(access_token, read);
      await entered.promise;
      await vi.advanceTimersByTimeAsync(15000);
      const response = await pending;
      expect(response.status).toBe(503);
      expect(response.body).not.toContain("private-canary");
      stalled.resolve();
      await new Promise((resolve) => setImmediate(resolve));
      expect(calls).toHaveLength(stage === "final" ? 1 : 0);
      expect(rt.pending.size).toBe(0);
      expect(rt.bufferedBytes).toBe(0);
    } finally {
      stalled.resolve();
      vi.useRealTimers();
    }
  },
);

test.each([
  ["sites", "search-sharepoint-sites", { search: "project" }, true],
  ["mail", "list-mail-messages", { search: "project" }, false],
  ["chats", "list-chat-messages", { chatId: "thread" }, false],
] as const)("%s pagination emits only executable skip continuations", async (group, operation, args, canSkip) => {
  const { state, connect, execute, calls } = await fixture();
  const { access_token } = await connect({ [group]: "read" });
  state.data = { value: [], "@odata.nextLink": "https://graph.microsoft.com/v1.0/items?$skip=7" };
  const input = { operation, revision, arguments: args };
  const page = JSON.parse((await execute(access_token, input)).body).result.structuredContent;
  expect(page.more).toBe(true);
  expect(Boolean(page.nextCursor)).toBe(canSkip);
  if (canSkip) {
    await execute(access_token, { ...input, cursor: page.nextCursor });
    expect(calls[1]?.args).toMatchObject({ ...args, skip: 7 });
  }
});

test("request receipts survive effect expiry, repeated rotation and more than 256 writes", async () => {
  const { c, db, rt, connect } = await fixture();
  const pair = await connect({ send: "write" });
  const session = await rt.grants.session(pair.access_token);
  const actions = new Actions(c, db);
  const context: Context = {
    session, signal: new AbortController().signal, fresh: async () => {}, progress() {}, snapshot: async () => { throw Error(); },
  };
  const sender = vi.fn(async () => {});
  const attempt = (i: number) => actions.execute(context, {
    ...send, requestId: "synthetic-request-" + i, arguments: { ...send.arguments, subject: "example " + i },
  }, async () => sender);
  let time = Date.now();
  vi.spyOn(Date, "now").mockImplementation(() => time);
  for (let i = 0; i < 256; i++) expect((await attempt(i)).status).toBe("accepted");
  await expect(attempt(256)).rejects.toMatchObject({ status: 429 });
  for (let period = 0; period < 3; period++) {
    time += 50 * 86400000;
    await actions.renew(session);
    expect((await attempt(0)).status).toBe("accepted");
  }
  expect((await attempt(256)).status).toBe("accepted");
  expect((await attempt(0)).status).toBe("accepted");
  expect(sender).toHaveBeenCalledTimes(257);
  await expect(actions.execute(context, { ...send, requestId: "synthetic-request-0" }, async () => sender))
    .rejects.toMatchObject({ status: 400 });
});

test("a failed final pre-dispatch check is recorded without permanently suppressing the effect", async () => {
  const { state, rt, connect, rpc, calls } = await fixture();
  const { access_token } = await connect({ send: "write" });
  const original = rt.grants.authoritative.bind(rt.grants);
  let checks = 0;
  vi.spyOn(rt.grants, "authoritative").mockImplementation(async token => {
    if (++checks === 3) throw Error("transient pre-dispatch outage");
    return original(token);
  });
  const write = async (requestId: string) => {
    const response = await rpc(access_token, "tools/call", { name: "write", arguments: { ...send, requestId } });
    return JSON.parse(response.body).result.structuredContent.status;
  };
  expect(await write("first-request-001")).toBe("notSent");
  expect(await write("first-request-001")).toBe("notSent");
  expect(calls).toHaveLength(0);
  state.code = 202;
  state.data = { message: "OK!" };
  expect(await write("fresh-request-002")).toBe("accepted");
  expect(calls).toHaveLength(1);
});
