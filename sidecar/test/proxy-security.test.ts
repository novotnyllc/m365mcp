import http from "node:http";
import { expect, test, vi } from "vitest";
import { client, listen, setup } from "./web.ts";
import { random } from "../src/crypto/pkce.ts";
import { tid, oid } from "./fixtures.ts";

test("preset routing and header replacement, log canary, auth challenge and explicit revoke", async () => {
  const { login, incoming, call, logs } = await setup();
  expect((await call("/mcp", "{}")).headers["www-authenticate"]).toContain("https://mcp.example.com/.well-known/");
  for (const [preset, target] of [
    ["Read-Only", "read"],
    ["Full Access", "write"],
  ] as const) {
    const pair = await login(preset);
    expect(pair.scope).toBe(target);
    const headers = {
      Authorization: "Bearer " + pair.access_token,
      Cookie: "canary",
      "X-Forwarded-For": "canary",
      "X-Refresh-Token": "canary",
    };
    const res = await call("/mcp", '{"jsonrpc":"2.0","method":"tools/list","id":1}', headers);
    expect(res.status).toBe(200);
    expect(incoming.at(-1)?.target).toBe(target);
    expect(incoming.at(-1)?.headers.authorization).toBe("Bearer delegated");
    expect(JSON.stringify(incoming)).not.toContain("canary");
    expect(res.headers["set-cookie"]).toBeUndefined();
    expect(res.headers["www-authenticate"]).toBeUndefined();
    expect((await call("/revoke", new URLSearchParams({ token: pair.refresh_token }))).status).toBe(200);
    expect((await call("/mcp", "{}", headers)).status).toBe(401);
  }
  expect(logs.join()).not.toMatch(/canary|delegated|@/);
  expect(logs.map(line => JSON.parse(line))).toContainEqual({ event: "mcp_request", status: 200 });
  for (const value of [tid, oid]) expect(logs.join()).not.toContain(value);
});
test("isolated attachment fallback, replay, active-content protection, raw path checks", async () => {
  let calls = 0;
  const miss = await listen(
    http.createServer((_req, res) => {
      calls++;
      res.writeHead(404).end();
    }),
  );
  const hit = await listen(
    http.createServer((_req, res) => {
      res
        .writeHead(++calls === 2 ? 200 : 404, { "Content-Type": "text/html", "Content-Disposition": "inline" })
        .end("html");
    }),
  );
  const { call, db, incoming } = await setup({
    PASSTHROUGH: JSON.stringify([{ path: "/attachment", origins: [miss, hit] }]),
  });
  const path = "/attachment?t=" + random();
  for (const bad of [
    "/attachment/../mcp",
    "/attachment%2f..%2ftoken",
    "//attachment;x",
    path + "&t=bad",
    "/attachment?x=bad",
  ]) {
    expect([400, 404]).toContain((await call(bad)).status);
  }
  const graphBearer = [
    Buffer.from(JSON.stringify({ alg: "RS256", typ: "JWT" })).toString("base64url"),
    Buffer.from(JSON.stringify({ aud: "https://graph.microsoft.com", scp: "User.Read" })).toString("base64url"),
    random(),
  ].join(".");
  for (const target of ["/attachment/../mcp", "/attachment%2f..%2ftoken"]) {
    for (const headers of [undefined, { Authorization: "Bearer " + graphBearer }]) {
      const response = await call(target, undefined, headers, "POST");
      expect([400, 404]).toContain(response.status);
      expect(response.headers["www-authenticate"]).toBeUndefined();
    }
  }
  expect((await call(path, "bad", { "Content-Length": "3" }, "GET")).status).toBe(400);
  expect(calls).toBe(0);
  expect(incoming).toHaveLength(0);
  expect(db.calls).toBe(0);
  const result = await call(path);
  expect(result.status).toBe(200);
  expect(result.headers).toMatchObject({
    "content-disposition": "attachment",
    "x-content-type-options": "nosniff",
    "content-security-policy": "sandbox; default-src 'none'",
  });
  expect((await call(path)).status).toBe(404);
});
test("attachment quota preserves listener capacity for another source", async () => {
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  let calls = 0;
  const origin = await listen(http.createServer((_req, res) => { calls++; res.writeHead(404).end(); }));
  const { call } = await setup({
    TRUSTED_PROXY_MODE: "aca",
    PASSTHROUGH: JSON.stringify([{ path: "/attachment", origins: [origin] }]),
  });
  const get = (ip: string) => call("/attachment?t=" + random(), undefined, { "X-Forwarded-For": ip });
  for (let i = 0; i < 15; i++) expect((await get("198.51.100.1")).status).toBe(404);
  expect((await get("198.51.100.1")).status).toBe(429);
  expect((await get("198.51.100.2")).status).toBe(404);
  expect(calls).toBe(16);
});
test("a grant cannot consume the entire upstream listener quota", async () => {
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const { call, login, incoming } = await setup();
  const first = await login(), second = await login();
  const list = (access: string) => call("/mcp", '{"jsonrpc":"2.0","method":"tools/list","id":1}', {
    authorization: "Bearer " + access,
  });
  for (let i = 0; i < 60; i++) expect((await list(first.access_token)).status).toBe(200);
  expect((await list(first.access_token)).status).toBe(429);
  expect((await list(second.access_token)).status).toBe(200);
  expect(incoming).toHaveLength(61);
});
test("public traffic cannot spend the reserve for authenticated sessions, renewal or revocation", async () => {
  const { rt, call, login, db } = await setup();
  const pair = await login();
  vi.spyOn(rt.requests, "take").mockReturnValue(false);
  const before = db.calls;
  const list = (access: string) => call("/mcp", '{"jsonrpc":"2.0","method":"tools/list","id":1}', {
    authorization: "Bearer " + access,
  });
  const renew = (refresh_token: string) => call("/token", new URLSearchParams({
    client_id: client, grant_type: "refresh_token", refresh_token,
  }));
  const revoke = (token: string) => call("/revoke", new URLSearchParams({ token }));
  expect((await call("/authorize")).status).toBe(429);
  expect((await list(random(64))).status).toBe(429);
  expect((await renew(random(64))).status).toBe(429);
  expect((await revoke(random(64))).status).toBe(429);
  expect(db.calls).toBe(before);
  expect((await list(pair.access_token)).status).toBe(200);
  const next = await renew(pair.refresh_token);
  expect(next.status).toBe(200);
  expect((await revoke(JSON.parse(next.body).refresh_token)).status).toBe(200);
  expect((await list(pair.access_token)).status).toBe(401);
});
test("overflow bounds OAuth parsing before validation and separates returning flows", async () => {
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const { rt, call, authorize, db } = await setup();
  const { cookie, state } = await authorize();
  vi.spyOn(rt.requests, "take").mockReturnValue(false);
  const before = db.calls;
  const reserved = vi.spyOn(rt.reserved, "take");
  for (let i = 0; i < 240; i++) await call("/token", new URLSearchParams());
  expect((await call("/token", "{}")).status).toBe(429);
  expect((await call("/revoke", "{}")).status).toBe(400);
  expect(db.calls).toBe(before);
  expect(reserved).not.toHaveBeenCalled();
  const cb = await call("/callback?code=mock&state=" + state, undefined, { cookie });
  expect(cb.status).toBe(303);
  const page = await call(cb.headers.location!, undefined, { cookie: cb.headers["set-cookie"]![0]!.split(";")[0]! });
  expect(page.status).toBe(200);
  expect(reserved).toHaveBeenCalledTimes(1);
});
test("the verified reserve enforces both source and shared limits and reopens next minute", async () => {
  const { rt, call, login } = await setup();
  const pair = await login();
  const clock = vi.spyOn(Date, "now").mockReturnValue(Date.now());
  vi.spyOn(rt.requests, "take").mockReturnValue(false);
  const request = () => call("/mcp", '{"jsonrpc":"2.0","method":"ping","id":1}', {
    authorization: "Bearer " + pair.access_token,
  });
  for (let i = 0; i < 119; i++) expect(rt.reserved.take("127.0.0.1", 120, 3000)).toBe(true);
  expect((await request()).status).toBe(200);
  expect((await request()).status).toBe(429);
  clock.mockReturnValue(Date.now() + 60000);
  for (let i = 0; i < 3000; i++) expect(rt.reserved.take("other" + i, 120, 3000)).toBe(true);
  expect((await request()).status).toBe(429);
  clock.mockReturnValue(Date.now() + 60000);
  expect((await request()).status).toBe(200);
});
test("an upstream authentication failure cannot challenge the MCP client for a new bearer", async () => {
  const origin = await listen(http.createServer((_req, res) => {
    res.writeHead(401, { "WWW-Authenticate": "Bearer" }).end("private");
  }));
  const { login, call } = await setup({
    PRESETS: JSON.stringify([{ name: "Read-Only", origin }]), ENTRA_SCOPES: "read",
  });
  const pair = await login();
  const reply = await call("/mcp", '{"jsonrpc":"2.0","method":"ping","id":1}', {
    authorization: "Bearer " + pair.access_token,
  });
  expect(reply.status).toBe(502);
  expect(reply.headers["www-authenticate"]).toBeUndefined();
  expect(reply.body).not.toContain("private");
});
test("payload caps close connections", async () => {
  const { call, login } = await setup({ MCP_BODY_LIMIT_BYTES: "10" });
  const pair = await login();
  for (const reply of [
    await call("/token", "x".repeat(16385)),
    await call("/mcp", "x".repeat(11), { Authorization: "Bearer " + pair.access_token }),
  ]) {
    expect(reply.status).toBe(413);
    expect(reply.headers.connection).toBe("close");
  }
});
test("10,000 anonymous requests spend zero database operations", async () => {
  const { call, db } = await setup();
  const fake = random(64);
  const calls = [
    () => call("/unknown"),
    () => call("/mcp", "{}", { Authorization: "Bearer " + fake }),
    () => call("/register", "{}"),
    () => call("/consent/" + random(16), undefined, { cookie: fake }),
    () => call("/authorize"),
    () => call("/token", new URLSearchParams({ grant_type: "authorization_code", code: fake })),
    () => call("/token", new URLSearchParams({ grant_type: "refresh_token", refresh_token: fake })),
    () => call("/revoke", new URLSearchParams({ token: fake })),
  ];
  // Exercise every handler beneath both ingress quotas, including the
  // 60 sign-in steps per source per minute.
  const start = Date.now();
  const clock = vi.spyOn(Date, "now");
  for (let i = 0; i < 50; i++) {
    clock.mockReturnValue(start + i * 60000);
    const replies = await Promise.all(Array.from({ length: 200 }, (_, n) => calls[n % calls.length]!()));
    const expected = [404, 401, 404, 400, 400, 400, 400, 200];
    expect(replies.map(r => r.status)).toEqual(replies.map((_, n) => expected[n % calls.length]));
  }
  expect(db.calls).toBe(0);
}, 30000);
test("warm authentication overhead under five milliseconds on average", async () => {
  const { login, rt } = await setup();
  const { access_token } = await login();
  await rt.grants.session(access_token);
  const start = performance.now();
  for (let i = 0; i < 1000; i++) await rt.grants.session(access_token);
  expect((performance.now() - start) / 1000).toBeLessThan(5);
});

test("strict HTTP framing rejects conflicting length and transfer encoding", async () => {
  const { base, db } = await setup();
  const net = await import("node:net");
  const socket = net.connect(Number(new URL(base).port), "127.0.0.1");
  socket.write(
    "POST /mcp HTTP/1.1\r\nHost: mcp.example.com\r\nContent-Length: 5\r\nTransfer-Encoding: chunked\r\n\r\n0\r\n\r\n",
  );
  let text = "";
  for await (const chunk of socket) text += chunk;
  expect(text).toContain("400 Bad Request");
  expect(db.calls).toBe(0);
});
test("readiness changes only after initialization and probes use no storage", async () => {
  const { createApp } = await import("../src/http/server.ts");
  const { c, rt, db } = await setup();
  const deferred = Promise.withResolvers<typeof rt>();
  const base = await listen(createApp(c, deferred.promise, () => {}));
  const status = (path: string) =>
    new Promise<number>((resolve, reject) => {
      http
        .get(base + path, { headers: { Host: "mcp.example.com" } }, (res) => {
          res.resume();
          resolve(res.statusCode!);
        })
        .on("error", reject);
    });
  expect(await status("/healthz")).toBe(200);
  expect(await status("/readyz")).toBe(503);
  deferred.resolve(rt);
  expect(await status("/readyz")).toBe(200);
  expect(db.calls).toBe(0);
});
test("shed unauthenticated flows before the database budget is exhausted", async () => {
  const { rt, call, login } = await setup();
  const pair = await login();
  const start = Date.now();
  const { vi } = await import("vitest");
  vi.spyOn(Date, "now").mockReturnValue(start + 1000);
  for (let i = 0; i < 45; i++) await rt.grants.db.read("mock", "mock");
  expect((await call("/authorize")).status).toBe(429);
  expect((await rt.grants.session(pair.access_token)).access).toBe("delegated");
});

test("50 racing HTTP redemptions revoke the winning grant despite budget pressure", async () => {
  const { begin, call, db } = await setup();
  const { verifier, client, redirect } = await import("./web.ts");
  const code = new URL((await (await begin()).approve()).headers.location!).searchParams.get("code")!;
  const body = new URLSearchParams({
    client_id: client,
    grant_type: "authorization_code",
    code,
    redirect_uri: redirect,
    code_verifier: verifier,
  });
  const results = await Promise.all(Array.from({ length: 50 }, () => call("/token", body)));
  expect(results.filter((r) => r.status === 200)).toHaveLength(1);
  expect([...db.rows.values()].filter((row) => row.pk.startsWith("grant:")).map((r) => r.status)).toEqual([
    "revoked",
  ]);
});

test("ACA trusts only the validated last address appended by ingress", async () => {
  const { vi } = await import("vitest");
  const { call } = await setup({ TRUSTED_PROXY_MODE: "aca" });
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const attempt = (forwarded: string) => call("/authorize", undefined, { "X-Forwarded-For": forwarded });
  expect((await call("/.well-known/oauth-authorization-server")).status).toBe(400);
  expect(
    (await call("/.well-known/oauth-authorization-server", undefined, { "X-Forwarded-For": "192.0.2.1, bad" }))
      .status,
  ).toBe(400);
  for (let i = 0; i < 60; i++) expect((await attempt("192.0.2." + i + ", 198.51.100.1")).status).toBe(400);
  expect((await attempt("192.0.2.91, 198.51.100.1")).status).toBe(429);
  expect((await attempt("192.0.2.91, 2001:db8::1")).status).toBe(400);
});
test("IPv6 callers share a sign-in budget across equivalent spellings and a /64", async () => {
  const { call } = await setup({ TRUSTED_PROXY_MODE: "aca" });
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const attempt = (ip: string) => call("/authorize", undefined, { "X-Forwarded-For": ip });
  for (let i = 0; i < 60; i++) expect((await attempt("2001:db8::" + i)).status).toBe(400);
  expect((await attempt("2001:0DB8:0:0:1:2:3:4")).status).toBe(429);
  expect((await attempt("2001:db8:0:1::1")).status).toBe(400);
});

test("mapped IPv4 and native addresses share a budget and zone IDs are rejected", async () => {
  const { rt, call } = await setup({ TRUSTED_PROXY_MODE: "aca" });
  const take = vi.spyOn(rt.requests, "take");
  const attempt = (ip: string) => call("/authorize", undefined, { "X-Forwarded-For": ip });
  await attempt("::ffff:192.0.2.1");
  await attempt("192.0.2.1");
  expect((await attempt("fe80::1%en0")).status).toBe(400);
  expect(take.mock.calls.map(([ip]) => ip)).toEqual(["192.0.2.1", "192.0.2.1"]);
});

test("a returning user can finish after the new sign-in quota is exhausted", async () => {
  const { call, authorize, exchange } = await setup();
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const { state, cookie } = await authorize();
  for (let i = 0; i < 60; i++) await call("/authorize");
  expect((await call("/authorize")).status).toBe(429);
  for (let i = 0; i < 61; i++) await call("/callback?state=invalid");
  expect(exchange).not.toHaveBeenCalled();
  const callback = await call("/callback?code=mock&state=" + state, undefined, { cookie });
  expect(callback.status).toBe(303);
  expect(exchange).toHaveBeenCalledTimes(1);
});

test("admit four per grant before the first storage read and coalesce the work", async () => {
  const { vi } = await import("vitest");
  const { call, login, db } = await setup();
  const pair = await login();
  const block = Promise.withResolvers<void>();
  const original = db.read.bind(db);
  const reads = vi.spyOn(db, "read").mockImplementation(async (pk, id) => {
    await block.promise;
    return original(pk, id);
  });
  let shed = 0;
  const requests = Array.from({ length: 8 }, async () => {
    const reply = await call("/mcp", '{"jsonrpc":"2.0","method":"tools/list"}', {
      Authorization: "Bearer " + pair.access_token,
    });
    if (reply.status === 429) shed++;
    return reply;
  });
  const completed = Promise.all(requests);
  try {
    await vi.waitFor(() => expect(shed).toBe(4));
    expect(reads).toHaveBeenCalledTimes(1);
  } finally {
    block.resolve();
    await completed;
  }
  expect((await completed).filter((x) => x.status === 200)).toHaveLength(4);
  expect(reads).toHaveBeenCalledTimes(2);
});
test("aggregate body budget spans grants, rejects excess early, and recovers after abort", async () => {
  const { base, call, login, rt } = await setup();
  const a = await login(),
    b = await login();
  const first = http.request(base, {
    path: "/mcp",
    method: "POST",
    headers: {
      Host: "mcp.example.com",
      Authorization: "Bearer " + a.access_token,
      "Content-Type": "application/json",
      "Content-Length": 10485760,
    },
  });
  first.on("error", () => {});
  first.write("{");
  const { vi } = await import("vitest");
  await vi.waitFor(() => expect(rt.pending.size).toBe(1));
  const second = () =>
    call("/mcp", '{"jsonrpc":"2.0","method":"tools/list"}', {
      Authorization: "Bearer " + b.access_token,
      "Transfer-Encoding": "chunked",
    });
  try {
    expect((await second()).status).toBe(429);
  } finally {
    first.destroy();
  }
  await vi.waitFor(() => expect(rt.pending.size).toBe(0));
  expect((await second()).status).toBe(200);
});

test("a grant revoked while its body is arriving cannot reach the listener", async () => {
  const { vi } = await import("vitest");
  const { base, call, login, rt, incoming } = await setup();
  const pair = await login();
  await rt.grants.session(pair.access_token);
  const result = Promise.withResolvers<number>();
  const request = http.request(
    base,
    {
      path: "/mcp",
      method: "POST",
      headers: {
        Host: "mcp.example.com",
        Authorization: "Bearer " + pair.access_token,
        "Content-Type": "application/json",
      },
    },
    (res) => {
      res.resume();
      result.resolve(res.statusCode!);
    },
  );
  request.on("error", result.reject);
  request.write('{"jsonrpc":"2.0","id":1,');
  try {
    await vi.waitFor(() => expect(rt.pending.size).toBe(1));
    expect((await call("/revoke", new URLSearchParams({ token: pair.refresh_token }))).status).toBe(200);
    request.end('"method":"tools/list"}');
    expect(await result.promise).toBe(401);
    expect(incoming).toHaveLength(0);
    expect(rt.bufferedBytes).toBe(0);
  } finally {
    request.destroy();
  }
});
