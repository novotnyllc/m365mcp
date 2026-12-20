import { referencePattern } from "@m365mcp/graph/src/references.ts";
import { PROGRAM_SEAL } from "../src/program-version.ts";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { buildWorker } from "../../../scripts/guest.mjs";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";
import { checkPath, client, digest, opaque } from "@m365mcp/broker/src/clients.ts";
import { auth, cookie, csrf, fixture as brokerFixture, issuer, location, oid, resource, tid } from "@m365mcp/broker/test/flow.mjs";
import { provider } from "@m365mcp/broker/test/provider.mjs";
import { baseScopes, delegatedScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { newIntentId } from "../src/effects.ts";
import { packPolicy } from "../src/deployed-policy.ts";
import { release } from "../src/release-selection.ts";
import { tools } from "../src/tools.ts";
import { canRun, programRight } from "../src/program-policy.ts";

const discover = "microsoft365_discover";
const execute = "microsoft365_execute";
const all = [...rights, programRight].map(r => r.id);
const app = resolve(import.meta.dirname, "..");
const config = JSON.parse(readFileSync(resolve(app, "wrangler.jsonc"), "utf8"));

// Exercise the actual Worker, OAuth exchange, DO, SQLite, Loader, Graph reader and proposal store.
// Only OIDC and provider HTTP are synthetic. All outbound requests are intercepted locally.
async function fixture(t, activate, staged = false, limit = "12") {
  assert.equal(config.worker_loaders, undefined);
  assert.equal(config.vars?.PROGRAMS_VERIFIED, undefined);
  assert.ok(config.compatibility_flags.includes("request_signal_passthrough"));
  const clientId = crypto.randomUUID();
  const microsoft = provider(null, { tid, oid, clientId });
  assert.equal(config.main, "src/index.ts");
  const catalog = staged ? [...release.rights, ...release.programRights] : rights;
  const union = staged ? release.delegatedScopes : delegatedScopes;
  const tenant = { invited: [oid], rights: [...catalog, programRight].map(r => r.id), approved: union, reviewed: union };
  function deployed(policy) {
    const text = JSON.stringify(policy);
    const value = staged ? packPolicy(text) : text;
    assert.ok(Buffer.byteLength(value) < 5000);
    return value;
  }
  const main = staged ? "src/release.ts" : config.main;
  const { modules, metafile } = await buildWorker({ entryPoints: [resolve(app, main)] });
  for (const path of ["/graph/src/registry.ts", "/m365/src/release-selection.ts", "/graph/src/search.ts"]) {
    assert.equal(Object.keys(metafile.inputs).some(input => input.endsWith(path)), staged);
  }
  const worker = { modules: true, compatibilityDate: config.compatibility_date };
  const [object] = config.durable_objects.bindings;
  const calls = [];
  let onRead;
  const options = {
    cf: false, host: "127.0.0.1", workers: [{
      ...worker, name: config.name, modules, compatibilityFlags: config.compatibility_flags,
      durableObjects: { [object.name]: { className: object.class_name, useSQLite: true } },
      ...(activate && { workerLoaders: { LOADER: {} } }),
      bindings: {
        ISSUER: issuer, ENTRA_CLIENT_ID: clientId, ...microsoft.pins,
        BROKER_KEYS: JSON.stringify({ active: "test", keys: { test: opaque() } }),
        BROKER_POLICY: deployed({ version: "test", tenants: { [tid]: tenant } }),
        ...(activate && { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: limit }),
      },
      serviceBindings: { ENTRA_OIDC: "oidc" },
      async outboundService(request) {
        const { origin, pathname } = new URL(request.url);
        if (origin === "https://login.microsoftonline.com") {
          const response = await microsoft.fetch(request);
          return Response.json(await response.json(), { status: response.status });
        }
        calls.push(request.method + " " + pathname);
        if (origin !== "https://graph.microsoft.com" || request.method !== "GET") return new Response(null, { status: 403 });
        if (pathname === "/v1.0/me") return Response.json({ id: oid });
        if (pathname === "/v1.0/organization") return Response.json({ value: [{ id: tid }] });
        if (pathname === "/v1.0/me/todo/lists") {
          await onRead?.();
          return Response.json({ value: [
            { id: "ListA=", displayName: "Travel", isOwner: true, isShared: false, wellknownListName: "none" },
          ] });
        }
        const message = { id: "one", conversationId: "thread", from: null, subject: "Mail",
          receivedDateTime: "2026-12-17T00:00:00Z", isRead: false };
        if (pathname === "/v1.0/me/messages/one") {
          return Response.json({ ...message, body: { contentType: "text", content: "Summary" } });
        }
        if (pathname !== "/v1.0/me/messages") return new Response(null, { status: 403 });
        await onRead?.();
        return Response.json({ value: [message] });
      },
    }, {
      ...worker, name: "oidc",
      script: `import { WorkerEntrypoint } from "cloudflare:workers";
        export default class extends WorkerEntrypoint {
          async getToken() { return (await this.env.ISSUE.fetch("https://fixture.invalid/")).text(); }
        }`,
      serviceBindings: { ISSUE: async () => new Response(await microsoft.assertion.getToken()) },
    }],
  };
  const runtime = new Miniflare(convertV4MiniflareOptions(options));
  t.after(() => runtime.dispose());

  // Reuse the same Durable Object and encryption keys across configuration changes.
  async function restart({ loader = true, seal = PROGRAM_SEAL, version = "test", permitted = tenant.rights, close = false } = {}) {
    const [app, oidc] = options.workers;
    const bindings = { ...app.bindings, PROGRAMS_VERIFIED: seal, PROGRAMS_MONTHLY_LIMIT: limit,
      BROKER_POLICY: deployed({ version, tenants: close ? {} : { [tid]: { ...tenant, rights: permitted } } }) };
    if (seal === null) delete bindings.PROGRAMS_VERIFIED;
    if (loader === "text") bindings.LOADER = "misconfigured";
    await runtime.setOptions(convertV4MiniflareOptions({ ...options, workers: [
      { ...app, bindings, workerLoaders: loader === true ? { LOADER: {} } : {} }, oidc,
    ] }));
  }

  function post(path, fields, headers) {
    return runtime.dispatchFetch(issuer + path, { method: "POST", redirect: "manual",
      body: new URLSearchParams(fields).toString(),
      headers: { "Content-Type": "application/x-www-form-urlencoded", ...headers } });
  }
  async function submit(page, selected = []) {
    assert.equal(page.status, 200);
    return post("/oauth/consent", [
      ["csrf", await csrf(page)], ["decision", "allow"], ...selected.map(id => ["right", id]),
    ], { Cookie: cookie(page), Origin: issuer });
  }
  function callback(page) {
    assert.equal(page.status, 303);
    return runtime.dispatchFetch(microsoft.callback(location(page)), { redirect: "manual", headers: { Cookie: cookie(page) } });
  }
  async function connect(selected, mcpClient = client, expectPrograms = activate) {
    const verifier = opaque();
    const login = await runtime.dispatchFetch(issuer + "/authorize?" + new URLSearchParams({
      ...auth, client_id: mcpClient, code_challenge: digest(verifier),
    }));
    const start = await login.clone().text();
    assert.match(start, /Productivity Connector/);
    assert.match(start, /Connect your Microsoft 365 work account\./);
    assert.doesNotMatch(start, /Scope Ferry/);
    const choices = await callback(await submit(login));
    const html = await choices.clone().text();
    assert.equal(html.includes('value="mail.programs"'), expectPrograms);
    assert.equal(html.includes('value="tasks.todo.programs"'), staged && expectPrograms);
    if (!expectPrograms) assert.equal(/\.programs\b/.test(html), false);
    assert.doesNotMatch(html, /<input\b[^>]*\schecked(?=[\s=/>])/i);
    const review = await submit(choices, selected);
    const forwarded = await callback(await submit(review));
    assert.equal(forwarded.status, 303);
    const code = new URL(location(forwarded)).searchParams.get("code");
    const response = await post("/token", {
      grant_type: "authorization_code", client_id: mcpClient, redirect_uri: auth.redirect_uri,
      code_verifier: verifier, code, resource,
    });
    assert.equal(response.status, 200);
    const { access_token } = await response.json();
    const requested = microsoft.calls.at(-1).get("scope");
    const expected = catalog.filter(r => selected.includes(r.id)).flatMap(r => r.scopes);
    for (const permission of union) {
      const present = requested.split(" ").some(scope => scope === permission || scope.endsWith("/" + permission));
      assert.equal(present, baseScopes.includes(permission) || expected.includes(permission));
    }
    async function rpc(name, input, readOnly = false, status = 200) {
      const result = await runtime.dispatchFetch(resource, {
        method: "POST", headers: {
          Accept: "application/json, text/event-stream", "Content-Type": "application/json",
          Authorization: "Bearer " + access_token, "MCP-Protocol-Version": "2025-06-18",
        },
        body: JSON.stringify({
          jsonrpc: "2.0", id: 1, method: name ? "tools/call" : "tools/list",
          params: name ? { name, arguments: input, _meta: {
            threadId: crypto.randomUUID(), progressToken: 3, "openai/readOnly": readOnly,
          } } : {},
        }),
      });
      assert.equal(result.status, status);
      if (status === 401) return assert.equal(await result.text(), "");
      const raw = await result.text();
      const { result: answer } = JSON.parse(raw);
      if (!name) {
        assert.ok(Buffer.byteLength(raw) < 5000);
        return answer.tools;
      }
      if (answer.isError) return answer;
      const text = answer.content[0].text;
      return name === execute ? JSON.parse(text) : text;
    }
    const summary = await rpc(discover, {});
    const revoke = () => post("/revoke", { client_id: mcpClient, token: access_token });
    return { revoke, rpc, summary, rev: summary.split("\n")[0].slice(4) };
  }
  return { connect, calls, restart, pauseReads(callback) { onRead = callback; } };
}

const taskList = "tasks.todo.lists";
const taskAccess = [taskList, "tasks.todo.programs"];
const taskCount = { reads: [taskList], code: 'return {data:(await read("tasks.todo.lists",{})).items.length}' };
const checkClient = issuer + checkPath;

const op = "mail.unread";
const program = { reads: [op], code: 'return {data:(await read("mail.unread", {})).items.length}' };

test("unconfigured Worker and ordinary grants keep the original mail contract", async t => {
  const { connect } = await fixture(t, false);
  const { rpc, rev, summary } = await connect(["mail.read"]);
  assert.doesNotMatch(summary, /mail\.programs/);
  assert.doesNotMatch(JSON.stringify(await rpc()), /JavaScript|"code"|"reads"/);
  assert.equal((await rpc(execute, { rev, ...program })).isError, true);
  assert.equal((await rpc(execute, { rev, op, args: {} })).items.length, 1);
});

test("a real Loader requires opt-in and only returns a separately reviewable proposal", async t => {
  const { calls, connect } = await fixture(t, true);
  const alone = await connect(["mail.programs"]);
  assert.match(alone.summary, /mail\.programs .* off/);
  assert.doesNotMatch(JSON.stringify(await alone.rpc()), /JavaScript|"code"|"reads"/);
  assert.equal((await alone.rpc(execute, { rev: alone.rev, ...program })).isError, true);
  assert.equal((await alone.rpc(execute, { rev: alone.rev, op, args: {} })).isError, true);
  const ordinary = await connect(["mail.read"]);
  assert.match(ordinary.summary, /mail\.programs .* off/);
  assert.doesNotMatch(await ordinary.rpc(discover, { op }), /JavaScript/);
  assert.equal((await ordinary.rpc(execute, { rev: ordinary.rev, ...program })).isError, true);
  const reader = await connect(["mail.read", "mail.programs"]);
  assert.doesNotMatch(await reader.rpc(discover, { op }), /optional proposal/i);
  assert.deepEqual(await reader.rpc(execute, { ...program, rev: reader.rev }), { data: 1, coverage: { calls: 1, complete: true } });
  const { rpc, rev, summary } = await connect(all);
  assert.match(summary, /mail\.programs .* on/);
  assert.match(await rpc(discover, { task: "javascript" }), /mail\.programs/);
  assert.match(await rpc(discover, { op }), /read\(op:"mail\.unread",args:/);
  const tools = await rpc();
  assert.deepEqual(tools.map(tool => tool.name), ["get_me", discover, execute]);
  assert.ok(tools[2].inputSchema.properties.code);
  calls.length = 0;
  const input = { rev, ...program };
  for (const invalid of [
    { rev: ordinary.rev }, { reads: [] }, { reads: [op, op] }, { reads: ["mail.send"] }, { reads: ["mail.other"] },
    { code: " " }, { code: "図".repeat(3000) }, { code: "return import('node:process')" },
    { account: "other" }, { op }, { args: {} }, { cursor: opaque() }, { status: opaque() }, { intentId: opaque() },
  ]) assert.equal((await rpc(execute, { ...input, ...invalid })).isError, true);
  assert.deepEqual(calls, []);
  assert.deepEqual(await rpc(execute, input, true), { data: 1, coverage: { calls: 1, complete: true } });
  assert.deepEqual(calls, ["GET /v1.0/me/messages"]);
  const detail = await rpc(discover, { op: "mail.send" });
  const { op: send, args, intentId } = JSON.parse(detail.split("example ")[1]);
  function propose(extra = {}) {
    return { ...input, code: "return " + JSON.stringify({ data: 1, proposal: { op: send, args, intentId, ...extra } }) };
  }
  assert.equal((await rpc(execute, propose(), true)).isError, true);
  assert.equal((await reader.rpc(execute, { ...propose(), rev: reader.rev })).isError, true);
  for (const extra of [{ rev }, { op }, { intentId: "bad" }, { args: { ...args, account: "other" } }]) {
    assert.equal((await rpc(execute, propose(extra))).isError, true);
  }
  assert.equal((await rpc(execute, { status: intentId })).status, "Unavailable");
  const { proposal, coverage } = await rpc(execute, propose());
  assert.deepEqual(coverage, { calls: 0, complete: false });
  assert.equal(proposal.status, "Proposed");
  assert.equal(proposal.intentId, intentId);
  assert.ok(proposal.approvalUrl.startsWith(issuer + "/approve?ticket="));
  assert.equal((await rpc(execute, { status: intentId })).status, "Proposed");
  assert.deepEqual(calls, ["GET /v1.0/me/messages"]);
});

test("MCP and a disposable program can exchange read-issued mail references on one connection", async t => {
  const { connect, calls } = await fixture(t, true);
  const { rpc, rev } = await connect(["mail.read", "mail.programs"]);
  calls.length = 0;
  const direct = await rpc(execute, { rev, op: "mail.list", args: {} });
  const { id } = direct.items[0];
  assert.match(id, referencePattern);
  const program = await rpc(execute, {
    rev, reads: ["mail.get"], code: 'return {data:(await read("mail.get",' + JSON.stringify({ id }) + ')).items[0]}',
  });
  assert.equal(program.data.body, "Summary");
  assert.match(program.data.id, referencePattern);
  assert.match(program.data.conversationId, referencePattern);
  const thread = await rpc(execute, { rev, op: "mail.thread", args: { id: program.data.conversationId } });
  assert.equal(thread.items[0].subject, "Mail");
  assert.deepEqual(calls, ["GET /v1.0/me/messages", "GET /v1.0/me/messages/one", "GET /v1.0/me/messages"]);
});

test("saving a Read mail reduction disables programs before replacement finishes", async t => {
  const f = brokerFixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, {
    baseScopes, rights: [...rights, programRight], audience: "https://graph.microsoft.com",
    async handle(_request, grant) {
      return Response.json({ active: canRun(grant), rev: grant.rev, advertised: !!tools(grant, true)[2].inputSchema.properties.code });
    },
  });
  Object.assign(f.tenant, { rights: all, approved: delegatedScopes, reviewed: delegatedScopes });
  f.restart();
  const { access_token } = await f.connect(["mail.read", "mail.programs"]);
  const before = await (await f.call(access_token)).json();
  assert.ok(before.active && before.advertised);
  const review = await f.review(["mail.programs"], access_token);
  assert.equal((await f.consent(review)).status, 303);
  const after = await (await f.call(access_token)).json();
  assert.equal(after.active, false);
  assert.equal(after.advertised, false);
  assert.notEqual(after.rev, before.rev);
});

for (const staged of [false, true]) {
  const name = staged ? "tasks.todo.lists" : op;
  test("revocation in flight stops the next " + name + " call and blocks guest output", async t => {
    const { connect, calls, pauseReads } = await fixture(t, true, staged);
    const { revoke, rpc, rev } = staged ? await connect(taskAccess, checkClient) :
      await connect(["mail.read", "mail.programs"]);
    calls.length = 0;
    const entered = Promise.withResolvers();
    const release = Promise.withResolvers();
    pauseReads(() => {
      entered.resolve();
      return release.promise;
    });
    const read = 'await read("' + name + '", {})';
    const pending = rpc(execute, { rev, reads: [name], code: read + "; return {data:" + read + "}" }, false, 401);
    try {
      await Promise.race([entered.promise, pending.then(() => assert.fail("no read"))]);
      assert.equal((await revoke()).status, 200);
    } finally {
      release.resolve();
    }
    await pending;
    assert.deepEqual(calls, [staged ? "GET /v1.0/me/todo/lists" : "GET /v1.0/me/messages"]);
  });
}

test("long display labels and every active mode fit one private listing", () => {
  const current = [...rights, programRight];
  const grant = {
    rights: current, eligible: current.map(r => ({ ...r, status: "on" })), recheck() {},
    identity: { name: "社".repeat(80), nickname: "山".repeat(80), email: "周".repeat(117) + "@例.社" },
    profileId: "pr_test",
  };
  const result = { resultType: "complete", cacheScope: "private", ttlMs: 0, tools: tools(grant, true) };
  const raw = JSON.stringify({ jsonrpc: "2.0", id: "a".repeat(126), result });
  assert.ok(Buffer.byteLength(raw) < 5000);
  assert.ok(raw.includes(grant.identity.email));
  for (const required of [programRight, rights[0]]) {
    const reduced = { ...grant, rights: current.filter(r => r !== required) };
    assert.equal(tools(reduced, true)[2].inputSchema.properties.code, undefined);
  }
});

test("release Worker starts offline with registered reads, scoped search and no implicit guest access", async t => {
  const { connect, calls } = await fixture(t, false, true);
  const op = "tasks.todo.lists";
  const { rpc, rev } = await connect([op]);
  assert.doesNotMatch(JSON.stringify(await rpc()), /JavaScript|"code"|"reads"/);
  assert.match(await rpc(discover, { op }), /tasks\.todo\.lists/);
  assert.equal((await rpc(execute, { rev, op, args: {} })).items[0].displayName, "Travel");
  assert.equal((await rpc(execute, { rev, op: "tasks.todo.tasks", args: {} })).isError, true);
  const page = await rpc(execute, { rev, op: "search.permitted", args: { query: "Travel", limit: 3, sources: [{ op }] } });
  assert.equal(page.items[0].title, "Travel");
  assert.equal(calls.filter(path => path === "GET /v1.0/me/todo/lists").length, 2);
});

test("release Loader intersects selected reads with each topic and never broadens mail programs", async t => {
  const { connect, calls } = await fixture(t, true, true);
  const list = "tasks.todo.lists";
  const taskProgram = { reads: [list], code: 'return {data:(await read("tasks.todo.lists", {})).items[0].displayName}' };
  const ordinary = await connect([list, "mail.read", "mail.programs"]);
  assert.doesNotMatch(await ordinary.rpc(discover, { op: list }), /JavaScript/);
  assert.equal((await ordinary.rpc(execute, { ...taskProgram, rev: ordinary.rev })).isError, true);
  const typed = await connect([list, "tasks.todo.programs"]);
  const details = await typed.rpc(discover, { op: list });
  assert.match(details, /JavaScript/);
  assert.doesNotMatch(details, /optional proposal/i);
  assert.ok((await typed.rpc())[2].inputSchema.properties.code);
  calls.length = 0;
  for (const reads of [[op], ["tasks.todo.tasks"], ["search.permitted"], ["mail.send"]]) {
    assert.equal((await typed.rpc(execute, { ...taskProgram, rev: typed.rev, reads })).isError, true);
  }
  assert.deepEqual(calls, []);
  assert.deepEqual(await typed.rpc(execute, { ...taskProgram, rev: typed.rev }, true), {
    data: "Travel", coverage: { calls: 1, complete: true },
  });
  assert.deepEqual(calls, ["GET /v1.0/me/todo/lists"]);
  const both = await connect([list, "tasks.todo.programs", "mail.read", "mail.programs", "mail.send"]);
  const mixed = { rev: both.rev, reads: [list, op], code: `return {data:[
    (await read("tasks.todo.lists",{})).items.length,(await read("mail.unread",{})).items.length]}` };
  assert.deepEqual(await both.rpc(execute, mixed), { data: [1, 1], coverage: { calls: 2, complete: true } });
  const proposal = { op: "mail.send", args: { to: ["test@example.invalid"], subject: "Travel", body: "Travel" },
    intentId: newIntentId() };
  for (const reads of [[list], [list, op]]) {
    const code = "return " + JSON.stringify({ data: null, proposal });
    assert.equal((await both.rpc(execute, { rev: both.rev, code, reads })).isError, true);
  }
});

test("full release consent, discovery and tool definitions stay bounded with the Loader enabled", async t => {
  const { connect } = await fixture(t, true, true);
  const selected = [...release.rights, ...release.programRights, programRight].map(r => r.id);
  const { rpc, summary } = await connect(selected);
  assert.ok(summary.startsWith("rev ") && Buffer.byteLength(JSON.stringify(summary)) <= 3440);
  const listing = await rpc();
  assert.ok(listing[2].inputSchema.properties.reads && listing[2].inputSchema.properties.intentId);
  const allowed = new Set(release.programReads.map(c => c.right.id));
  assert.equal(release.programRights.length, new Set(release.programReads.map(c => c.operation.topic)).size);
  for (const { operation } of release.programReads) {
    const detail = await rpc(discover, { op: operation.op });
    assert.ok(typeof detail === "string" && detail.includes("JavaScript"), operation.op);
  }
  for (const op of ["search.permitted", "mail.send", "excel.functions.abs"]) {
    assert.ok(!allowed.has(op));
    assert.doesNotMatch(await rpc(discover, { op }), /JavaScript/);
  }
});

test("expanded connection check needs the Loader and exact seal before offering any program choice", async t => {
  const { connect, restart, calls } = await fixture(t, true, true);
  const active = await connect(taskAccess, checkClient);
  for (const config of [{ loader: false }, { loader: "text" }, { seal: null }, { seal: "true" },
    { seal: PROGRAM_SEAL.split(".")[0] }]) {
    await restart(config);
    assert.doesNotMatch(JSON.stringify(await active.rpc()), /JavaScript|"code"|"reads"/);
    assert.equal((await active.rpc(execute, { rev: active.rev, ...taskCount })).isError, true);
    const { rpc, rev, summary } = await connect([taskList, "mail.read"], checkClient, false);
    assert.doesNotMatch(summary, /\.programs/);
    assert.doesNotMatch(JSON.stringify(await rpc()), /JavaScript|"code"|"reads"/);
    assert.doesNotMatch(await rpc(discover, { op: taskList }), /JavaScript/);
    calls.length = 0;
    assert.equal((await rpc(execute, { rev, ...taskCount })).isError, true);
    assert.deepEqual(calls, []);
    assert.equal((await rpc(execute, { rev, op: taskList, args: {} })).items[0].displayName, "Travel");
  }
});

for (const limit of ["12", "300"]) {
  test("expanded programs require fresh enrollment after withdrawal at monthly budget " + limit, async t => {
    const { restart, connect, calls } = await fixture(t, true, true, limit);
    const { rpc, rev } = await connect(taskAccess, checkClient);
    const run = grant => grant.rpc(execute, { rev: grant.rev, ...taskCount }, true);
    const expected = { data: 1, coverage: { calls: 1, complete: true } };
    assert.deepEqual(await run({ rpc, rev }), expected);
    await restart({ version: "withdrawn", permitted: [taskList] });
    const reduced = (await rpc(discover, {})).split("\n")[0].slice(4);
    assert.notEqual(reduced, rev);
    assert.doesNotMatch(JSON.stringify(await rpc()), /JavaScript|"code"|"reads"/);
    calls.length = 0;
    for (const revision of [rev, reduced]) assert.equal((await run({ rpc, rev: revision })).isError, true);
    assert.deepEqual(calls, []);
    assert.equal((await rpc(execute, { rev: reduced, op: taskList, args: {} })).items[0].displayName, "Travel");
    await restart({ version: "restored" });
    const restored = (await rpc(discover, {})).split("\n")[0].slice(4);
    assert.notEqual(restored, reduced);
    assert.equal((await run({ rpc, rev: restored })).isError, true);
    const fresh = await connect(taskAccess, checkClient);
    assert.deepEqual(await run(fresh), expected);
    calls.length = 0;
    for (const denied of ["tasks.todo.tasks", "mail.unread", "search.permitted"]) {
      assert.equal((await fresh.rpc(execute, { rev: fresh.rev, ...taskCount, reads: [denied] })).isError, true);
    }
    assert.deepEqual(calls, []);
  });
}

test("packed expanded Worker retires grants permanently when the tenant closes", async t => {
  const { connect, restart } = await fixture(t, false, true);
  const prior = await connect([taskList], checkClient);
  await restart({ loader: false, close: true });
  await prior.rpc(undefined, undefined, false, 401);
  await restart({ loader: false });
  await prior.rpc(undefined, undefined, false, 401);
  const fresh = await connect([taskList], checkClient);
  assert.doesNotMatch(JSON.stringify(await fresh.rpc()), /JavaScript|"code"|"reads"/);
});
