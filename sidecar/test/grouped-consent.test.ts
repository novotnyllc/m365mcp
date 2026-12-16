import http from "node:http";
import { expect, test, vi } from "vitest";
import { client, redirect, verifier, listen, setup, params } from "./web.ts";
import { Interaction } from "../src/entra/oauth-client.ts";

const cell = (tool: string, scope: string) => ({ description: "Allow " + tool, tools: [tool], scopes: [scope] });
const catalog = {
  readPreset: "Read-Only",
  writePreset: "Full Access",
  groups: [
    {
      id: "mail",
      label: "Mail",
      read: cell("view-mail", "Mail.Read"),
      write: cell("change-mail", "Mail.ReadWrite"),
    },
    {
      id: "events",
      label: "Events",
      read: cell("list-events", "Events.Read"),
      write: cell("edit-event", "Events.Write"),
    },
    { id: "send", label: "Send", write: cell("send-mail", "Mail.Send") },
    {
      id: "advanced",
      label: "Advanced",
      read: cell("search-all", "Mail.Read"),
      write: cell("combined", "Mail.ReadWrite"),
      requiresAll: true,
    },
  ],
  supersedes: { "Mail.ReadWrite": "Mail.Read" },
};
const locked = ["Mail.Read", "Mail.ReadWrite", "Events.Read", "Events.Write", "Mail.Send"];
const mixed = {
  "access.mail": "read",
  "access.events": "write",
  "access.send": "none",
  "access.advanced": "none",
};
async function fixture(doc: unknown = catalog) {
  const requests: { listener: string; method: string; name?: string }[] = [];
  const tools = [
    "view-mail",
    "change-mail",
    "list-events",
    "edit-event",
    "send-mail",
    "search-all",
    "combined",
    "new-unreviewed",
  ];
  let listType = "application/json";
  const listener = async (listener: string, scopes_supported: string[]) =>
    listen(
      http.createServer(async (req, res) => {
        if (req.url?.startsWith("/.well-known")) return res.end(JSON.stringify({ scopes_supported }));
        let body = "";
        for await (const chunk of req) body += chunk;
        const { method, params, id } = JSON.parse(body);
        requests.push({ listener, method, name: params?.name });
        const list = method === "tools/list";
        const result = list ? { tools: tools.map((name) => ({ name })), nextCursor: "next" } : { listener };
        const message = JSON.stringify({ jsonrpc: "2.0", id, result });
        res.setHeader("Content-Type", list ? listType : "application/json");
        res.end(list && listType === "text/event-stream" ? "event: message\ndata: " + message + "\n\n" : message);
      }),
    );
  const read = await listener("read", ["Mail.Read", "Events.Read"]);
  const write = await listener(
    "write",
    locked.filter((x) => x !== "Mail.Read"),
  );
  const app = await setup({
    ALLOWED_SCOPES: locked.join(","),
    PRESETS: JSON.stringify([
      { name: catalog.readPreset, origin: read },
      { name: catalog.writePreset, origin: write },
    ]),
    PERMISSION_GROUPS: JSON.stringify(doc),
  });
  const begin = async (scope?: string) => {
    const { cb, page, cookie } = await app.begin(scope);
    const csrf = /name="csrf" value="([^"]+)"/.exec(page.body)![1]!;
    const submit = (fields: Record<string, string> = mixed, decision = "approve", duplicate = false) => {
      const body = new URLSearchParams({ csrf, decision, ...fields });
      if (duplicate) body.append("access.mail", "write");
      return app.call(cb.headers.location!, body, { cookie, origin: app.c.PUBLIC_BASE_URL });
    };
    return { cookie, submit, csrf, page, path: cb.headers.location! };
  };
  const redeem = (location: string, scope?: string) =>
    app.call(
      "/token",
      new URLSearchParams({
        grant_type: "authorization_code",
        code: new URL(location).searchParams.get("code")!,
        client_id: client,
        redirect_uri: redirect,
        code_verifier: verifier,
        ...(scope === undefined ? {} : { scope }),
      }),
    );
  const login = async (fields: Record<string, string> = mixed) => {
    const result = await (await begin()).submit(fields);
    expect(result.status).toBe(302);
    const token = await redeem(result.headers.location!);
    expect(token.status).toBe(200);
    return JSON.parse(token.body) as { access_token: string; refresh_token: string; scope: string };
  };
  const rotate = (token: string) =>
    app.call(
      "/token",
      new URLSearchParams({ grant_type: "refresh_token", client_id: client, refresh_token: token }),
    );
  const rpc = (token: string, method: string, name?: string, headers: Record<string, string> = {}) =>
    app.call("/mcp", JSON.stringify({ jsonrpc: "2.0", id: 1, method, params: { name } }), {
      authorization: "Bearer " + token,
      ...headers,
    });
  return {
    ...app,
    begin,
    redeem,
    login,
    rotate,
    rpc,
    requests,
    setType: (type: string) => {
      listType = type;
    },
  };
}

test("scope details describe only visible choices in each section", async () => {
  const { choices, scopeMask } = await import("../src/permissions.ts");
  const mail = {
    ...catalog.groups[0],
    section: "Communication",
    read: { ...catalog.groups[0]!.read!, scopes: ["Mail.Read", "Events.Read"] },
  };
  const { c, rt } = await fixture({
    ...catalog, writeCapableReadScopes: ["Events.Read"], groups: [mail, ...catalog.groups.slice(1)],
  });
  const visible = (requested?: string[]) => choices(c, rt.scopes, scopeMask(requested, locked)).groups!;
  expect(visible()[0]).toMatchObject({
    section: "Communication",
    readScopes: ["Events.Read", "Mail.Read"],
    readRequiresWrite: ["Events.Read"],
    writeScopes: ["Events.Read", "Mail.ReadWrite"],
  });
  const readOnly = visible(["Mail.Read", "Events.Read"])[0]!;
  expect(readOnly.write).toBeUndefined();
  expect(readOnly).not.toHaveProperty("writeScopes");
  const justWrite = visible(["Mail.ReadWrite", "Events.Read"])[0]!;
  expect(justWrite.read).toBeUndefined();
  expect(justWrite).not.toHaveProperty("readScopes");
  expect(justWrite).not.toHaveProperty("readRequiresWrite");
  expect(justWrite).toMatchObject({ writeIncludesRead: true, writeScopes: ["Events.Read", "Mail.ReadWrite"] });
  expect(visible(["Mail.Send"])[0]).not.toHaveProperty("writeIncludesRead");
  expect(visible(["Mail.Send"])).toMatchObject([{ id: "send", writeScopes: ["Mail.Send"] }]);
});

test("audit events report decisions without client, URL, code or token content", async () => {
  const { begin, login, rotate, call, logs, redeem } = await fixture();
  await (await begin()).submit({}, "cancel");
  const pair = await login();
  const refreshed = JSON.parse((await rotate(pair.refresh_token)).body);
  await call("/revoke", new URLSearchParams({ token: refreshed.refresh_token }));
  const issued = await (await begin()).submit();
  const target = issued.headers.location!;
  expect((await redeem(target)).status).toBe(200);
  expect((await redeem(target)).status).toBe(400);
  const entries = logs.map(line => JSON.parse(line));
  expect(entries.flatMap(row => row.event ? [row.event] : [])).toEqual([
    "consent_cancelled", "consent_approved", "grant_issued", "grant_refreshed", "revocation_requested",
    "consent_approved", "grant_issued", "replay_revoked",
  ]);
  for (const row of entries) {
    expect(Object.keys(row).every(k => ["tid", "oid", "event", "status"].includes(k))).toBe(true);
  }
  const output = logs.join();
  for (const value of [client, redirect, verifier, new URL(target).searchParams.get("code")!, pair.access_token,
    pair.refresh_token, refreshed.refresh_token, "initial-refresh", "canary", "@"]) expect(output).not.toContain(value);
});

test("a mixed grant uses the full listener but exposes only approved tools and scopes", async () => {
  const { login, rpc, requests, refresh, rotate, call } = await fixture();
  const pair = await login();
  expect(pair.scope.split(" ").sort()).toEqual(["Events.Read", "Events.Write", "Mail.Read"]);
  expect(refresh).toHaveBeenCalledWith(
    expect.anything(),
    "initial-refresh",
    expect.arrayContaining(["Mail.Read"]),
    true,
  );
  const list = await rpc(pair.access_token, "tools/list");
  expect(list.status).toBe(200);
  expect(JSON.parse(list.body).result).toEqual({
    tools: [{ name: "view-mail" }, { name: "list-events" }, { name: "edit-event" }],
    nextCursor: "next",
  });
  for (const name of ["view-mail", "list-events", "edit-event"])
    expect((await rpc(pair.access_token, "tools/call", name)).status).toBe(200);
  expect(requests.every((r) => r.listener === "write")).toBe(true);
  const count = requests.length;
  for (const name of ["change-mail", "send-mail", "combined", "search-all", "new-unreviewed"])
    expect((await rpc(pair.access_token, "tools/call", name)).status).toBe(403);
  for (const method of ["tools/execute", "resources/read", "prompts/get", "tasks/get", "TOOLS/CALL"]) {
    const reply = await rpc(pair.access_token, method, "view-mail");
    expect(reply.status).toBe(403);
    expect(reply.headers["www-authenticate"]).toBe('Bearer error="insufficient_scope"');
    expect(JSON.parse(reply.body).error).toBe("insufficient_scope");
  }
  for (const headers of [{ "mcp-method": "tools/list" }, { "mcp-name": "change-mail" }] as Record<
    string,
    string
  >[])
    expect((await rpc(pair.access_token, "tools/call", "view-mail", headers)).status).toBe(400);
  expect(
    (
      await call("/mcp", '[{"jsonrpc":"2.0","id":1,"method":"tools/list"}]', {
        authorization: "Bearer " + pair.access_token,
      })
    ).status,
  ).toBe(400);
  expect(requests).toHaveLength(count);
  const response = await rotate(pair.refresh_token);
  expect(response.status).toBe(200);
  const next = JSON.parse(response.body);
  expect(next.scope).toBe(pair.scope);
  expect((await rpc(next.access_token, "tools/call", "change-mail")).status).toBe(403);
  expect((await call("/revoke", new URLSearchParams({ token: next.refresh_token }))).status).toBe(200);
  expect((await rpc(next.access_token, "tools/list")).status).toBe(401);
});
test("all read stays on read and full coverage never infers advanced tools", async () => {
  const { login, rpc, requests } = await fixture();
  const read = await login({ ...mixed, "access.events": "read" });
  expect((await rpc(read.access_token, "tools/call", "view-mail")).status).toBe(200);
  expect(requests.at(-1)?.listener).toBe("read");
  expect((await rpc(read.access_token, "tools/call", "search-all")).status).toBe(403);
  const all = { ...mixed, "access.mail": "write", "access.send": "write" };
  const full = await login(all);
  expect(full.scope.split(" ")).not.toContain("Mail.Read");
  expect((await rpc(full.access_token, "tools/call", "combined")).status).toBe(403);
  const advanced = await login({ ...all, "access.advanced": "write" });
  expect((await rpc(advanced.access_token, "tools/call", "combined")).status).toBe(200);
});
test("combined prerequisites permit cross-service read without batch writes", async () => {
  const { begin, redeem, rpc } = await fixture();
  const pending = await begin("Mail.ReadWrite Events.Read");
  expect(pending.page.body).toContain('name="access.advanced" value="read"');
  expect(pending.page.body).not.toContain('name="access.advanced" value="write"');
  const issued = await pending.submit({
    "access.mail": "write", "access.events": "read", "access.advanced": "read",
  });
  expect(issued.status).toBe(302);
  const pair = JSON.parse((await redeem(issued.headers.location!)).body);
  expect(pair.scope.split(" ").sort()).toEqual(["Events.Read", "Mail.ReadWrite"]);
  expect((await rpc(pair.access_token, "tools/call", "search-all")).status).toBe(200);
  expect((await rpc(pair.access_token, "tools/call", "combined")).status).toBe(403);
});

test("a hidden prerequisite cannot be satisfied by another area's broader scope", async () => {
  const { choices, scopeMask } = await import("../src/permissions.ts");
  const { c, rt } = await fixture();
  c.PERMISSION_GROUPS = {
    ...catalog,
    groups: [
      c.PERMISSION_GROUPS!.groups[0]!,
      { id: "shared", label: "Shared", read: cell("shared-mail", "Mail.Read") },
      c.PERMISSION_GROUPS!.groups[3]!,
    ],
  };
  const offered = choices(c, rt.scopes, scopeMask(["Mail.ReadWrite"], locked)).groups!;
  expect(offered.map(group => group.id)).toEqual(["mail"]);
});

test("grant inspection distinguishes identical scopes and rejects stale catalog labels", async () => {
  const { manage } = await import("../src/cli.ts");
  const { tid, oid } = await import("./fixtures.ts");
  const { login, db } = await fixture();
  const all = { ...mixed, "access.mail": "write", "access.send": "write" };
  await login(all);
  await login({ ...all, "access.advanced": "write" });
  const list = () => manage(["list-grants", "--tid", tid, "--oid", oid], db);
  try {
    vi.stubEnv("PERMISSION_GROUPS", JSON.stringify(catalog));
    const rows = await list();
    expect(Array.isArray(rows) && rows.length).toBe(2);
    if (!Array.isArray(rows)) throw Error();
    expect(rows[0]!.scopes).toEqual(rows[1]!.scopes);
    expect(rows.filter(row => row.permissions?.some(p => p.id === "advanced" && p.access === "read and write"))).toHaveLength(1);
    vi.stubEnv("PERMISSION_GROUPS", JSON.stringify({ ...catalog, groups: catalog.groups.toReversed() }));
    expect(await list()).toMatchObject([{ catalogRequired: true }, { catalogRequired: true }]);
  } finally {
    vi.unstubAllEnvs();
  }
});

test("incomplete, ambiguous, empty and inconsistent approvals never mint credentials", async () => {
  const { begin, refresh } = await fixture();
  for (const fields of [
    { preset: "Full Access" },
    { ...mixed, preset: "Full Access" },
    { ...mixed, extra: "yes" },
    { "access.mail": "read" },
    { ...mixed, "access.mail": "none", "access.events": "none" },
    { ...mixed, "access.send": "read" },
    { ...mixed, "access.events": "all" },
    { ...mixed, "access.events": "none", "access.advanced": "read" },
    { ...mixed, "access.advanced": "write" },
    { ...mixed, "access.mail": "write", "access.advanced": "write" },
  ] as Record<string, string>[]) {
    const reply = await (await begin()).submit(fields);
    expect(reply.status).toBe(400);
    expect(reply.headers.location).toBeUndefined();
  }
  expect(refresh).not.toHaveBeenCalled();
});
test("a correctable empty selection never consumes the approval or permits a replay", async () => {
  const { begin, call, refresh } = await fixture();
  const { path, cookie, csrf, submit } = await begin();
  const body = new URLSearchParams({
    ...mixed, "access.mail": "none", "access.events": "none", decision: "approve", csrf,
  });
  const result = await call(path, body, { cookie, accept: "text/html" });
  expect(result.status).toBe(400);
  expect(result.body).toContain('name="csrf"');
  expect(result.body).not.toContain("initial-refresh");
  expect(refresh).not.toHaveBeenCalled();
  expect((await submit()).status).toBe(302);
  expect((await submit()).status).toBe(400);
  expect(refresh).toHaveBeenCalledTimes(1);
});
test("duplicates fail and cancellation does not require a selection", async () => {
  const { begin, refresh } = await fixture();
  expect((await (await begin()).submit(mixed, "approve", true)).status).toBe(400);
  const pending = await begin();
  const cancel = await pending.submit({}, "cancel");
  expect(cancel.status).toBe(302);
  expect(cancel.headers["set-cookie"]![0]).toContain("Max-Age=0");
  const destination = new URL(cancel.headers.location!);
  expect(destination.origin + destination.pathname).toBe(redirect);
  expect(Object.fromEntries(destination.searchParams)).toEqual({
    error: "access_denied",
    state: "clientState",
    iss: "https://mcp.example.com",
  });
  expect((await pending.submit()).status).toBe(400);
  expect(refresh).not.toHaveBeenCalled();
});
test("incremental approval retrieves the original selection without returning state to the client", async () => {
  const { begin, refresh, call, redeem, rpc } = await fixture();
  const { cookie, submit } = await begin();
  refresh.mockRejectedValueOnce(new Interaction());
  const next = new URL((await submit()).headers.location!);
  expect(next.searchParams.get("scope")?.split(" ")).toContain("Mail.Read");
  expect(next.searchParams.get("scope")?.split(" ")).not.toContain("Mail.ReadWrite");
  const final = await call("/callback?code=incremental&state=" + next.searchParams.get("state"), undefined, {
    cookie,
  });
  expect(final.status).toBe(302);
  expect([...new URL(final.headers.location!).searchParams.keys()]).toEqual(["code", "state", "iss"]);
  const pair = JSON.parse((await redeem(final.headers.location!)).body);
  expect((await rpc(pair.access_token, "tools/call", "change-mail")).status).toBe(403);
});

test("null, foreign and duplicate decisions cannot cancel or approve a connection", async () => {
  const { begin, call, refresh } = await fixture();
  const pending = await begin();
  const body = new URLSearchParams({ csrf: pending.csrf, decision: "cancel" });
  for (const origin of ["null", "https://other.example.org"]) {
    const reply = await call(pending.path, body, { cookie: pending.cookie, origin });
    expect(reply.status).toBe(400);
    expect(reply.headers.location).toBeUndefined();
  }
  body.append("decision", "approve");
  const duplicate = await call(pending.path, body, { cookie: pending.cookie });
  expect(duplicate.status).toBe(400);
  expect(duplicate.headers.location).toBeUndefined();
  expect((await pending.submit({ csrf: "wrong" }, "cancel")).status).toBe(400);
  expect((await pending.submit({}, "cancel")).status).toBe(302);
  expect(refresh).not.toHaveBeenCalled();
});
test("invalid or stale browser interactions provide restart guidance without redirecting or echoing input", async () => {
  const { call, begin } = await fixture();
  const { path, cookie, submit } = await begin();
  await submit({}, "cancel");
  for (const target of [path, "/callback?state=privateCanary", "/authorize?client_id=privateCanary"]) {
    const error = await call(target, undefined, { cookie, accept: "text/html,application/xhtml+xml" });
    expect(error.status).toBe(target.startsWith("/callback") ? 403 : 400);
    expect(error.headers["content-type"]).toContain("text/html");
    expect(error.headers["referrer-policy"]).toBe("no-referrer");
    expect(error.headers.location).toBeUndefined();
    expect(error.body).toContain("Start a new connection");
    expect(error.body).not.toContain("privateCanary");
    expect(error.body).not.toContain(path);
    expect((await call(target, undefined, { cookie })).body).toBe('{"error":"invalid_request"}');
  }
  const api = await call("/token", new URLSearchParams({ grant_type: "authorization_code" }), {
    accept: "text/html",
  });
  expect(api.headers["content-type"]).toBe("application/json");
});

test("unknown and incomplete scope requests fail locally without initiating login", async () => {
  const { call, db, exchange } = await fixture();
  for (const scope of [
    "out.of.policy",
    "Events.Write",
    "Mail.Read Events.Write",
    "Mail.Read Mail.Read",
    "",
    "Mail.Read  Mail.Send",
  ]) {
    const response = await call("/authorize?" + new URLSearchParams({ ...params, scope }));
    expect(response).toMatchObject({ status: 400, body: '{"error":"invalid_scope"}' });
    expect(response.headers.location).toBeUndefined();
  }
  expect(exchange).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
});
test("a narrowed request limits the visible choices and rejects injected controls", async () => {
  const { begin, refresh, redeem, rpc } = await fixture();
  const request = await begin("Mail.Read");
  expect(request.page.body).toContain('name="access.mail" value="read"');
  expect(request.page.body).not.toContain('name="access.mail" value="write"');
  expect(request.page.body).not.toMatch(/name="access\.(events|send|advanced)"/);
  for (const fields of [
    mixed,
    { "access.mail": "write" },
    { "access.mail": "read", "access.send": "write" },
  ] as Record<string, string>[]) {
    expect((await (await begin("Mail.Read")).submit(fields)).status).toBe(400);
  }
  expect(refresh).not.toHaveBeenCalled();
  const success = await request.submit({ "access.mail": "read" });
  const pair = JSON.parse((await redeem(success.headers.location!)).body);
  expect(pair.scope).toBe("Mail.Read");
  expect((await rpc(pair.access_token, "tools/call", "search-all")).status).toBe(403);
  const full = await begin(locked.join(" "));
  expect((await full.submit()).status).toBe(302);
});
test("unsupported refresh scope changes never rotate the token or contact Entra", async () => {
  const { login, call, refresh } = await fixture();
  const pair = await login();
  refresh.mockClear();
  const exchange = (scope: string) =>
    call(
      "/token",
      new URLSearchParams({
        grant_type: "refresh_token",
        client_id: client,
        refresh_token: pair.refresh_token,
        scope,
      }),
    );
  for (const scope of ["Mail.Read", "Mail.Send", pair.scope + " Mail.Send", "", "invalid"]) {
    expect(await exchange(scope)).toMatchObject({ status: 400, body: '{"error":"invalid_scope"}' });
  }
  expect(refresh).not.toHaveBeenCalled();
  expect((await exchange(pair.scope.split(" ").reverse().join(" "))).status).toBe(200);
  expect(refresh).toHaveBeenCalledTimes(1);
  expect((await exchange("Mail.Send")).status).toBe(400);
  expect(refresh).toHaveBeenCalledTimes(1);
});
test("generic preset mode also respects the requested scope", async () => {
  const { begin, refresh } = await setup();
  const read = await begin("read");
  expect(read.page.body).not.toContain("Full Access");
  expect((await read.approve("Full Access")).status).toBe(400);
  expect(refresh).not.toHaveBeenCalled();
  expect((await (await begin("read")).approve()).status).toBe(302);
});
test("rejecting a changed scope at code exchange leaves the approved code usable", async () => {
  const { begin, redeem } = await fixture();
  const approval = await (await begin("Mail.Read")).submit({ "access.mail": "read" });
  expect(await redeem(approval.headers.location!, "Mail.Send")).toMatchObject({
    status: 400,
    body: '{"error":"invalid_scope"}',
  });
  expect((await redeem(approval.headers.location!, "Mail.Read")).status).toBe(200);
});

test("initial login cannot cross a policy change before the consent screen", async () => {
  const { authorize, call, exchange, c } = await fixture();
  const { cookie, state } = await authorize("Mail.Read");
  c.ALLOW_GUESTS = !c.ALLOW_GUESTS;
  const result = await call("/callback?code=fake&state=" + state, undefined, { cookie });
  expect(result.status).toBe(403);
  expect(result.headers.location).toBeUndefined();
  expect(exchange).not.toHaveBeenCalled();
});

test("a small chunked discovery request can share the budget with its reply", async () => {
  const { login, rpc, c, rt } = await fixture();
  c.MCP_BODY_LIMIT_BYTES = 16 * 1024 * 1024;
  const pair = await login();
  const list = () => rpc(pair.access_token, "tools/list", undefined, { "transfer-encoding": "chunked" });
  expect((await list()).status).toBe(200);
  expect(rt.bufferedBytes).toBe(0);
  expect(rt.pending.size).toBe(0);
});

test.each(["read", "write"] as const)("fixed scopes validate only reachable listeners for %s-only catalogs", async level => {
  const { discover } = await import("../src/http/server.ts");
  const { c } = await fixture();
  c.ENTRA_SCOPES = locked;
  const group = { id: "one", label: "One", [level]: cell("first", "Events.Read") };
  c.PERMISSION_GROUPS = { ...catalog, groups: [group] };
  const active = level === "read" ? catalog.readPreset : catalog.writePreset;
  for (const p of c.PRESETS) p.tools = p.name === active ? ["first"] : ["unused"];
  await expect(discover(c)).resolves.toBeDefined();
  for (const p of c.PRESETS) p.tools = ["unused"];
  await expect(discover(c)).rejects.toThrow();
});

test("fixed scopes cannot mask an incompatible listener tool policy", async () => {
  const { discover } = await import("../src/http/server.ts");
  const { c } = await fixture();
  c.ENTRA_SCOPES = locked;
  for (const preset of c.PRESETS) {
    preset.tools = ["view-mail"];
    await expect(discover(c)).rejects.toThrow();
    delete preset.tools;
  }
});

test.each([7200, undefined])("a changed grant ceiling (%s) invalidates pending and issued approvals", async (ttl) => {
  const { c, begin, redeem, refresh, call } = await fixture();
  c.ABSOLUTE_GRANT_TTL_S = 3600;
  const pending = await begin();
  const issued = await (await begin()).submit();
  expect(issued.status).toBe(302);
  const incremental = await begin();
  refresh.mockRejectedValueOnce(new Interaction());
  const next = new URL((await incremental.submit()).headers.location!);
  c.ABSOLUTE_GRANT_TTL_S = ttl;
  const callback = await call("/callback?code=incremental&state=" + next.searchParams.get("state"), undefined, {
    cookie: incremental.cookie,
  });
  expect(callback.status).toBe(403);
  expect((await pending.submit()).status).toBe(400);
  expect((await redeem(issued.headers.location!)).status).toBe(400);
});

test("catalog mismatch, moved permissions and duplicate listener scopes block startup", async () => {
  const { discover } = await import("../src/http/server.ts");
  const { c } = await fixture();
  for (const metadata of [
    ["Mail.Read", "Events.Read", "Mail.Send"],
    ["Mail.Read", "Mail.Send"],
    ["Mail.Read", "Events.Read", "Events.Read"],
    ["Mail.Read"],
  ]) {
    const origin = await listen(
      http.createServer((_req, res) => res.end(JSON.stringify({ scopes_supported: metadata }))),
    );
    const changed = { ...c, PRESETS: c.PRESETS.map((p, i) => (i ? p : { ...p, origin })) };
    await expect(discover(changed)).rejects.toThrow();
    expect((await discover({ ...changed, ENTRA_SCOPES: locked })).get(catalog.readPreset)).toEqual(locked);
  }
});
test("catalog validation rejects malformed levels, overlapping tools and out-of-lock scopes", async () => {
  const { parseConfig } = await import("../src/config.ts");
  const { env } = await import("./fixtures.ts");
  const parse = (doc: unknown) =>
    parseConfig({ ...env, ALLOWED_SCOPES: locked.join(","), PERMISSION_GROUPS: JSON.stringify(doc) });
  const initial = catalog.groups[0]!;
  for (const change of [
    { groups: [] },
    { groups: [initial, initial] },
    { readPreset: "missing" },
    { groups: [{ ...initial, write: initial.read }] },
    { groups: [{ ...initial, read: cell("fake", "Bad.Read") }] },
    { groups: [{ id: "a", label: "A" }] },
    { groups: [{ ...initial, requiresAll: true }, catalog.groups[1]] },
    { supersedes: { "Mail.Read": "Mail.Read" } },
  ])
    expect(() => parse({ ...catalog, ...change })).toThrow();
});

test("advanced read requires all readable rows, allows mixed choices and never implies advanced write", async () => {
  const { login, rpc } = await fixture();
  const pair = await login({ ...mixed, "access.advanced": "read" });
  expect((await rpc(pair.access_token, "tools/call", "search-all")).status).toBe(200);
  expect((await rpc(pair.access_token, "tools/call", "combined")).status).toBe(403);
});
test("streaming and non-JSON list responses never disclose unreviewed names", async () => {
  const { login, rpc, setType, rt } = await fixture();
  const pair = await login();
  for (const type of ["text/event-stream", "text/plain"]) {
    setType(type);
    const list = await rpc(pair.access_token, "tools/list");
    expect(list.status).toBe(502);
    expect(list.body).not.toContain("new-unreviewed");
    expect(rt.bufferedBytes).toBe(0);
  }
});

test.each(["pending", "incremental", "code", "warm", "cold", "grace"])(
  "changed policy invalidates %s before Entra or tool access",
  async (mode) => {
    const { begin, refresh, exchange, c, call, redeem, rpc, rotate, requests, db } = await fixture();
    const pending = await begin();
    const change = () => {
      refresh.mockClear();
      exchange.mockClear();
      c.PERMISSION_GROUPS!.groups[0]!.read!.tools[0] = "replaced-tool";
    };
    if (mode === "pending") {
      change();
      expect((await pending.submit()).status).toBe(400);
    } else {
      if (mode === "incremental") refresh.mockRejectedValueOnce(new Interaction());
      const result = await pending.submit();
      const location = result.headers.location!;
      if (mode === "incremental") {
        change();
        const state = new URL(location).searchParams.get("state");
        expect(
          (await call("/callback?code=fake&state=" + state, undefined, { cookie: pending.cookie })).status,
        ).toBe(403);
      } else if (mode === "code") {
        change();
        expect((await redeem(location)).status).toBe(400);
      } else {
        const pair = JSON.parse((await redeem(location)).body);
        if (mode === "warm") expect((await rpc(pair.access_token, "tools/list")).status).toBe(200);
        if (mode === "grace") expect((await rotate(pair.refresh_token)).status).toBe(200);
        requests.length = 0;
        change();
        if (mode === "warm") expect((await rpc(pair.access_token, "tools/list")).status).toBe(401);
        else expect((await rotate(pair.refresh_token)).status).toBe(400);
        expect([...db.rows.values()].find((row) => row.type === "grant")?.status).toBe("revoked");
      }
    }
    expect(exchange).not.toHaveBeenCalled();
    expect(refresh).not.toHaveBeenCalled();
    expect(requests).toHaveLength(0);
  },
);

test.each(["ALLOW_GUESTS", "ENTRA_CLIENT_ID", "PUBLIC_BASE_URL", "listener", "tools"])(
  "generic warm grants recheck %s",
  async (key) => {
    const { login, c, rt, db } = await setup();
    const pair = await login();
    await rt.grants.session(pair.access_token);
    if (key === "listener") c.PRESETS[0]!.origin = c.PRESETS[1]!.origin;
    else if (key === "tools") c.PRESETS[0]!.tools = ["different"];
    else if (key === "ALLOW_GUESTS") c.ALLOW_GUESTS = !c.ALLOW_GUESTS;
    else if (key === "PUBLIC_BASE_URL") c.PUBLIC_BASE_URL = "https://changed.example.org";
    else c.ENTRA_CLIENT_ID = crypto.randomUUID();
    await expect(rt.grants.session(pair.access_token)).rejects.toThrow();
    expect([...db.rows.values()].find((row) => row.type === "grant")?.status).toBe("revoked");
  },
);

test("changing an authenticated vector cannot add tools even with identical scope sets", async () => {
  const { login, rpc, db, requests } = await fixture();
  const pair = await login();
  const grant = [...db.rows.values()].find((row) => row.type === "grant")!;
  expect(grant.preset.endsWith(".rwnn")).toBe(true);
  grant.preset = grant.preset.slice(0, -1) + "r";
  expect((await rpc(pair.access_token, "tools/call", "search-all")).status).not.toBe(200);
  expect(requests).toHaveLength(0);
});
