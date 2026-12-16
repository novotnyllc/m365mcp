import { createServer, request } from "node:http";
import { expect, test, vi } from "vitest";
import { config, env, fixture, frame } from "../../controller/test/fixture.ts";
import { server } from "../../controller/src/http.ts";
import { createAnalysis } from "../src/analysis.ts";
import { revision } from "../src/catalog.ts";
import type { Analysis, Context } from "../src/dispatch.ts";
import { installServices } from "../src/services.ts";
import { compactFixture, protocol } from "./compact-fixture.ts";
import { listen } from "./web.ts";

const days = Array.from({ length: 7 }, (_, i) => "2026-01-0" + (i + 1));
const analysis: Analysis = {
  shape: "daily-v1",
  revision,
  from: days[0]!,
  days: 7,
  requestId: "unique-request-01",
  reads: [
    { operation: "list-mail-messages", arguments: {} },
    { operation: "get-calendar-view", arguments: {} },
  ],
  program: `function analyze({input1, input2}) {
    // source-canary
    return {rows:input1.map(({day,isRead}) => ({
      day,unread:Number(!isRead),meetings:input2.filter(e=>e.day===day && !e.isCancelled).length
    }))};
  }`,
};

function context(pk = "opaque-pk"): Context {
  return {
    session: { pk, tid: "tenant", oid: "user", client_id: "client" } as Context["session"],
    signal: new AbortController().signal,
    progress: vi.fn(),
    fresh: vi.fn(async () => {}),
    snapshot: vi.fn(async () => ({ rows: [], more: false })),
  };
}

test.each([false, true])(
  "seven-day analysis reserves before reads and deletes before returning daily aggregates, modern=%s",
  async (modern) => {
    const f = fixture();
    const events: string[] = [];
    const base = await listen(server(f.handler));
    const send: typeof fetch = async (url, init) => {
      expect(init?.redirect).toBe("error");
      const route = String(url).slice(config.origin.length);
      events.push(route);
      return fetch(base + route, init);
    };
    const listener = () =>
      listen(
        createServer(async (req, res) => {
          let text = "";
          for await (const chunk of req) text += chunk;
          const { id, params } = JSON.parse(text);
          events.push(params.name);
          const mail = params.name === "list-mail-messages";
          const data = {
            ...(mail && { "@odata.nextLink": "https://graph.microsoft.com/capability-canary" }),
            value: days.map((day, i) =>
              mail
                ? { receivedDateTime: day + "T03:04:05Z", isRead: i % 2 === 0, subject: "subject-canary" }
                : {
                    start: { dateTime: day + "T07:08:09", timeZone: "UTC" },
                    isCancelled: i === 3,
                    id: "calendar-canary",
                  },
            ),
          };
          res.writeHead(200, { "content-type": "application/json" });
          res.end(
            JSON.stringify({
              id,
              jsonrpc: "2.0",
              result: {
                _meta: { http_status: 200 },
                content: [{ type: "text", text: JSON.stringify(data) }],
              },
            }),
          );
        }),
      );
    const app = await compactFixture({
      PRESETS: JSON.stringify([
        { name: "Read-Only", origin: await listener() },
        { name: "Full Access", origin: await listener() },
      ]),
    });
    installServices(app.rt, env, send);
    const { access_token } = await app.connect({ mail: "read", calendars: "read" });
    const rows = days.map((day, i) => ({ day, unread: i % 2, meetings: Number(i !== 3) }));
    f.sandbox.run.mockImplementationOnce(async () => {
      events.push("exec");
      return frame(JSON.stringify({ rows }));
    });
    f.sandbox.remove.mockImplementationOnce(async () => {
      events.push("delete");
    });
    const { headers, meta } = protocol(modern, "analyze");
    const params = { name: "analyze", arguments: analysis, _meta: { ...meta, progressToken: "step" } };
    const response = await app.rpc(access_token, "tools/call", params, {
      ...headers,
      accept: "application/json, text/event-stream",
    });
    events.push("result");
    expect(events).toEqual([
      "/reserve",
      "list-mail-messages",
      "get-calendar-view",
      "/launch",
      "exec",
      "delete",
      "result",
    ]);
    const data = response.body
      .split("\n")
      .filter((s) => s.startsWith("data: "))
      .map((s) => JSON.parse(s.slice(6)));
    expect(data.slice(0, -1).map((d) => d.params.message)).toEqual(["fetching", "analyzing", "cleaning up"]);
    expect(data.at(-1).result.structuredContent).toMatchObject({
      rows,
      truncated: true,
      coverage: [
        { alias: "input1", rows: 7, more: true },
        { alias: "input2", rows: 7, more: false },
      ],
    });
    expect(Buffer.byteLength(response.body)).toBeLessThan(32768);
    const packet = Buffer.from(f.sandbox.run.mock.calls[0]![2]);
    expect(packet.readUInt32BE()).toBe(packet.length - 4);
    expect(JSON.parse(packet.subarray(4).toString())).toEqual({
      program: analysis.program,
      inputs: {
        input1: days.map((day, i) => ({ day, isRead: i % 2 === 0 })),
        input2: days.map((day, i) => ({ day, isCancelled: i === 3 })),
      },
    });
    expect(
      response.body + f.logs.join() + JSON.stringify([...f.db.rows.values()]) + app.logs.join(),
    ).not.toMatch(/canary|isRead|isCancelled|delegated|analyze\(/);
    expect(
      JSON.parse((await app.rpc(access_token, "tools/call", params, headers)).body).result.structuredContent,
    ).toEqual({ status: "closed" });
    expect(events.slice(7)).toEqual(["/reserve"]);
  },
);

test("valid empty inputs and zero rows are supported; signing rotation cannot change a caller's run ID", async () => {
  const f = fixture(),
    c = context();
  const service = createAnalysis(env, f.send);
  expect(await service(c, analysis)).toMatchObject({ rows: [], truncated: false });
  const next = fixture(1000, f.db, { ...config, key: Buffer.alloc(32, 5) });
  const rotated = createAnalysis(
    { ...env, ANALYSIS_SIGNING_KEY: Buffer.alloc(32, 5).toString("base64") },
    next.send,
  );
  await expect(rotated(c, analysis)).rejects.toMatchObject({ status: 400 });
  expect(c.snapshot).toHaveBeenCalledTimes(2);
  expect(next.sandbox.create).not.toHaveBeenCalled();
  expect(await service(context("different-pk"), analysis)).toMatchObject({ rows: [] });
  expect(f.sandbox.create).toHaveBeenCalledTimes(2);
  expect(JSON.stringify(f.requests)).not.toMatch(/opaque-pk|different-pk|client|tenant-canary/);
});

test("no read on disabled controller, unavailable counters, invalid reply or unknown transport outcome", async () => {
  const f = fixture();
  const c = context();
  const disabled = fixture(1000, f.db, { ...config, enabled: false });
  const forged = async () =>
    new Response('{"status":"reserved"}', {
      headers: { "content-type": "application/json", "x-analysis-signature": "a".repeat(64) },
    });
  const oversized = async () =>
    new Response(" ".repeat(9000), { headers: { "content-type": "application/json" } });
  f.db.beforeCommit = () => {
    throw Error("canary");
  };
  for (const send of [
    f.send,
    disabled.send,
    forged,
    oversized,
    async () => {
      throw Error("canary");
    },
  ]) {
    expect(await createAnalysis(env, send)(c, analysis)).toMatchObject({
      status: "unavailable",
      message: expect.stringContaining("direct lookup"),
    });
  }
  expect(c.snapshot).not.toHaveBeenCalled();
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("validate broker side limits before submission and reject extra listener fields before launch", async () => {
  const f = fixture(),
    c = context();
  const service = createAnalysis(env, f.send);
  for (const invalid of [
    { ...analysis, program: "🙂".repeat(4097) },
    { ...analysis, reads: [{ operation: "get-me", arguments: {} }] },
    { ...analysis, reads: [{ operation: "list-mail-messages", arguments: { filter: "unsafe" } }] },
    { ...analysis, days: 32 },
    { ...analysis, reads: Array(5).fill(analysis.reads[0]) },
  ])
    await expect(service(c, invalid)).rejects.toMatchObject({ status: 400 });
  expect(f.requests).toEqual([]);
  for (const [index, rows] of [
    [{ day: days[0], isRead: true, body: "canary" }],
    Array(101).fill({ day: days[0], isRead: true }),
  ].entries()) {
    c.snapshot = async () => ({ rows, more: false });
    await expect(service(c, { ...analysis, requestId: analysis.requestId + index })).rejects.toThrow();
  }
  expect(f.requests.map((r) => r.purpose)).toEqual(["reserve", "cancel", "reserve", "cancel"]);
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("revoke before launch, fail a snapshot, or disconnect while fetching cancels the unspent reservation", async () => {
  for (const scenario of ["revoke", "snapshot", "disconnect"]) {
    const f = fixture(),
      c = context();
    const abort = new AbortController();
    c.signal = abort.signal;
    if (scenario === "revoke")
      c.fresh = vi.fn().mockResolvedValueOnce(undefined).mockRejectedValueOnce(Error());
    else
      c.snapshot = async () => {
        if (scenario === "snapshot") throw Error();
        abort.abort();
        return { rows: [], more: false };
      };
    await expect(createAnalysis(env, f.send)(c, analysis)).rejects.toThrow();
    expect(f.requests.map((r) => r.purpose)).toEqual(["reserve", "cancel"]);
    expect(f.db.rows.get("admission")!.value).toMatchObject({ active: [] });
  }
});

test("suppress final disclosure on revocation or a response replayed from a different run", async () => {
  const f = fixture(),
    c = context();
  c.fresh = vi
    .fn()
    .mockResolvedValueOnce(undefined)
    .mockResolvedValueOnce(undefined)
    .mockRejectedValueOnce(Error());
  await expect(createAnalysis(env, f.send)(c, analysis)).rejects.toThrow();
  expect(f.sandbox.remove).toHaveBeenCalledTimes(1);
  let prior: Response | undefined;
  const send: typeof fetch = async (url, init) => {
    if (String(url).endsWith("/launch") && prior) return prior;
    const res = await f.send(url, init);
    if (String(url).endsWith("/launch")) prior = res.clone();
    return res;
  };
  const service = createAnalysis(env, send);
  expect(await service(context("a"), analysis)).toMatchObject({ rows: [] });
  expect(await service(context("b"), analysis)).toMatchObject({ status: "unavailable" });
});

test("require a pinned internal East US 2 HTTPS origin and exactly one base64-encoded 32-byte key", () => {
  for (const url of [
    undefined,
    "http://a.internal.b.eastus2.azurecontainerapps.io",
    config.origin + "/redirect",
    config.origin + "@example.org",
    config.origin + "?key=x",
    config.origin + ".invalid",
    config.origin.replace(".internal.", "."),
    config.origin.replace("eastus2", "westus"),
  ])
    expect(() => createAnalysis({ ...env, ANALYSIS_CONTROLLER_URL: url })).toThrow();
  for (const key of [undefined, "short", env.ANALYSIS_SIGNING_KEY + "=", Buffer.alloc(31).toString("base64")])
    expect(() => createAnalysis({ ...env, ANALYSIS_SIGNING_KEY: key })).toThrow();
});

test("controller accepts health checks but rejects unsigned, oversized and extraneous routes", async () => {
  const f = fixture();
  const base = await listen(server(f.handler));
  expect((await fetch(base + "/healthz")).status).toBe(200);
  for (const path of ["/reserve", "/launch", "/reconcile", "/reconcile?run=1", "/cancel", "/other"]) {
    const res = await fetch(base + path, {
      method: "POST",
      body: "{}",
      headers: { "content-type": "application/json" },
    });
    expect(res.status).toBe(403);
  }
  const res = await fetch(base + "/reserve", {
    method: "POST",
    body: "x".repeat(2050),
    headers: { "content-type": "application/json", "x-analysis-signature": "f".repeat(64) },
  });
  expect(res.status).toBe(403);
  expect(f.db.rows.size).toBe(0);
});

test("exact discovery previews the real output contract, cost estimate and reservation with no data retrieval", async () => {
  const app = await compactFixture();
  const { access_token } = await app.connect();
  app.rt.services.analysis = vi.fn();
  for (const { operation } of analysis.reads) {
    const response = await app.rpc(access_token, "tools/call", { name: "discover", arguments: { operation } });
    const detail = JSON.parse(response.body).result.structuredContent.analysis;
    expect(detail.estimate).toContain("$0.000015 for 2 active seconds");
    expect(detail.reservation).toContain("120 XS guest seconds");
    expect(detail.reservation).toContain("$0.008445");
    expect(detail.reservation).toContain("245 attempts");
    expect(detail.result).toContain("0 to 400");
    expect(Buffer.byteLength(response.body)).toBeLessThanOrEqual(12288);
  }
  expect(app.rt.services.analysis).not.toHaveBeenCalled();
  expect(app.incoming).toHaveLength(0);
});

test.each([false, true])(
  "suspension preserves search and prevents named fallback, modern=%s",
  async (modern) => {
    const f = fixture(1000, undefined, { ...config, enabled: false });
    const app = await compactFixture();
    installServices(app.rt, env, f.send);
    const { access_token } = await app.connect();
    const invoke = async (name: string, args: object) => {
      const { headers, meta } = protocol(modern, name);
      const response = await app.rpc(
        access_token,
        "tools/call",
        { name, arguments: args, _meta: meta },
        headers,
      );
      return { status: response.status, ...JSON.parse(response.body) };
    };
    const denied = await invoke("analyze", analysis);
    expect(denied.result.structuredContent.status).toMatch(/unavailable|configuration/);
    expect((await invoke("list-mail-messages", {})).error).toBeTruthy();
    expect(
      (await invoke("discover", { query: "unread mail" })).result.structuredContent.items.length,
    ).toBeGreaterThan(0);
    for (const record of app.db.rows.values()) if (record.type === "grant") record.status = "revoked";
    expect((await invoke("analyze", analysis)).status).toBe(401);
    expect(app.incoming).toHaveLength(0);
    expect(f.sandbox.create).not.toHaveBeenCalled();
  },
);

test.each([false, true])(
  "client disconnect while reading cancels the held reservation, modern=%s",
  async (modern) => {
    const f = fixture();
    const started = Promise.withResolvers<void>();
    const canceled = Promise.withResolvers<void>();
    const listener = await listen(createServer(() => started.resolve()));
    const app = await compactFixture({
      PRESETS: JSON.stringify([
        { name: "Read-Only", origin: listener },
        { name: "Full Access", origin: "http://127.0.0.1:1" },
      ]),
    });
    installServices(app.rt, env, async (url, init) => {
      const response = await f.send(url, init);
      if (String(url).endsWith("/cancel")) canceled.resolve();
      return response;
    });
    const { access_token } = await app.connect({ mail: "read", calendars: "read" });
    const { headers, meta } = protocol(modern, "analyze");
    const req = request(app.base + "/mcp", {
      method: "POST",
      headers: {
        ...headers,
        host: "mcp.example.com",
        authorization: "Bearer " + access_token,
        "content-type": "application/json",
      },
    });
    req.on("error", () => {});
    req.end(
      JSON.stringify({
        jsonrpc: "2.0",
        id: 1,
        method: "tools/call",
        params: { name: "analyze", arguments: analysis, _meta: meta },
      }),
    );
    await started.promise;
    req.destroy();
    await canceled.promise;
    expect(f.requests.map((r) => r.purpose)).toEqual(["reserve", "cancel"]);
    expect(f.sandbox.create).not.toHaveBeenCalled();
  },
);

test("broker pause prevents analysis admission and all Graph reads", async () => {
  const app = await compactFixture({ ANALYSIS_PAUSED: "true" });
  app.rt.services.analysis = vi.fn();
  const { access_token } = await app.connect();
  const response = await app.rpc(access_token, "tools/call", { name: "analyze", arguments: analysis });
  expect(JSON.parse(response.body).result.structuredContent.status).toBe("paused");
  expect(app.rt.services.analysis).not.toHaveBeenCalled();
  expect(app.incoming).toHaveLength(0);
});
