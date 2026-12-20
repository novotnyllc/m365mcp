import assert from "node:assert/strict";
import test from "node:test";
import type { Right } from "@m365mcp/broker/src/oauth.ts";
import { handle, rights } from "../src/backend.ts";

const [read, write] = rights;
const rpc = (method: string, params: unknown = {}) => ({ jsonrpc: "2.0", id: "client-id", method, params });
const readCall = rpc("tools/call", { name: "fixture_read", arguments: { target: "sample" } });
const writeCall = rpc("tools/call", { name: "fixture_write", arguments: { target: "sample", value: "probe" } });
const result = (text: string) => ({ content: [{ type: "text", text }] });
const wire = (text: string) => ({ jsonrpc: "2.0", id: 1, result: result(text) });

function harness(selected: readonly Right[], respond = () => Response.json(wire("sample"))) {
  const calls: Request[] = [];
  const reasons: string[] = [];
  const dispatches: string[] = [];
  const identity = { async getToken() { return "gateway.proof.signature"; } };
  const access = {
    rights: selected,
    recheck() {},
    async dispatch<T>(id: string, prepare: (bearer: string) => () => Promise<T>) {
      dispatches.push(id);
      return prepare("same-broad-upstream-token")();
    },
  };
  async function send(body: unknown, headers = {}) {
    const request = new Request("https://ferry.example.invalid/mcp", {
      method: "POST", body: typeof body === "string" ? body : JSON.stringify(body),
      headers: {
        "Content-Type": "application/json", Authorization: "Bearer caller-secret", Cookie: "session=caller-secret",
        "X-Scope-Ferry-Contract": "caller-secret", "X-Forwarded-Host": "caller-secret",
        "X-Scope-Ferry-Identity": "caller-secret", ...headers,
      },
    });
    return handle(request, access, {
      BACKEND_OIDC: identity,
      BACKEND: {
        async fetch(request) {
          calls.push(request);
          return respond();
        },
      },
    }, { count(reason) { reasons.push(reason); } });
  }
  async function json(body: unknown, headers = {}) {
    return JSON.parse(await (await send(body, headers)).text());
  }
  return { calls, dispatches, access, identity, send, json, reasons };
}

test("initialize, ping and filtered listings are local and use the same contract as calls", async () => {
  const { json, send, dispatches } = harness([read]);
  for (const protocolVersion of ["2025-06-18", "2025-11-25"]) {
    const init = await json(rpc("initialize", { protocolVersion, capabilities: {}, clientInfo: { name: "test", version: "1" } }));
    assert.equal(init.result.protocolVersion, protocolVersion);
    assert.equal(init.result.serverInfo.name, "scope-ferry");
    assert.equal(init.result.serverInfo.title, "Sample Workspace");
    const headers = { "MCP-Protocol-Version": protocolVersion };
    assert.equal((await send({ jsonrpc: "2.0", method: "notifications/initialized" }, headers)).status, 202);
    assert.deepEqual((await json(rpc("ping"), headers)).result, {});
    const { tools } = (await json(rpc("tools/list"), headers)).result;
    assert.equal(tools.length, 1);
    assert.equal(tools[0].name, "fixture_read");
    assert.equal(tools[0].annotations.readOnlyHint, true);
    assert.deepEqual(tools[0].inputSchema, {
      type: "object", properties: { target: { type: "string", const: "sample" } },
      required: ["target"], additionalProperties: false,
    });
  }
  assert.deepEqual(dispatches, []);
});

test("reconstructs the exact private request and projects the result without caller credentials", async () => {
  const { json, calls, dispatches } = harness([read]);
  const response = await json(rpc("tools/call", {
    _meta: { "openai/readOnly": true, progressToken: "caller-secret" },
    arguments: { target: "sample" }, name: "fixture_read",
  }));
  assert.deepEqual(response, { jsonrpc: "2.0", id: "client-id", result: result("sample") });
  assert.deepEqual(dispatches, ["fixture.read"]);
  assert.equal(calls.length, 1);
  const [request] = calls;
  assert.ok(request);
  assert.equal(request.url, "https://backend.invalid/mcp");
  assert.equal(request.method, "POST");
  assert.equal(request.redirect, "manual");
  assert.deepEqual(Object.fromEntries(request.headers), {
    "x-scope-ferry-identity": "gateway.proof.signature",
    accept: "application/json, text/event-stream", authorization: "Bearer same-broad-upstream-token",
    "content-type": "application/json", "mcp-protocol-version": "2025-11-25", "x-scope-ferry-contract": "fixture-v2",
  });
  assert.equal(await request.text(), JSON.stringify({ ...readCall, id: 1 }));
});

test("a write requires its own current local grant even when the upstream bearer is identical", async () => {
  const sibling = harness([read]);
  const writer = harness(rights, () => Response.json(wire("simulated")));
  assert.ok((await sibling.json(writeCall)).error);
  assert.deepEqual(sibling.dispatches, []);
  assert.deepEqual((await writer.json(writeCall)).result, result("simulated"));
  const readOnly = { _meta: { "openai/readOnly": true } };
  assert.equal((await writer.json(rpc("tools/list", readOnly))).result.tools.length, 1);
  assert.ok((await writer.json(rpc("tools/call", { ...readOnly, name: "fixture_write", arguments: write.limits.arguments }))).error);
  writer.access.rights = [read];
  assert.ok((await writer.json(writeCall)).error);
  assert.deepEqual(writer.dispatches, ["fixture.write"]);
  assert.equal(writer.calls.length, 1);
  assert.equal(await writer.calls[0]?.text(), JSON.stringify({ ...writeCall, id: 1 }));
});

test("unreviewed contracts stay hidden and cannot dispatch", async () => {
  for (const changed of [
    { revision: "fixture-v1" }, { effect: "write" }, { mode: "admin" }, { scopes: ["Fixture.Write"] },
    { limits: { ...read.limits, arguments: { target: "other" } } }, { id: "fixture.new" },
  ]) {
    const { json, dispatches } = harness([{ ...read, ...changed }]);
    assert.deepEqual((await json(rpc("tools/list"))).result.tools, []);
    assert.ok((await json(readCall)).error);
    assert.deepEqual(dispatches, []);
  }
});

test("invalid, mixed and ambiguous calls never reach dispatch", async () => {
  const { send, json, dispatches } = harness(rights);
  const target = { target: "sample" };
  for (const body of [
    null, [readCall, writeCall], [readCall], { ...readCall, id: null }, { ...readCall, action: "write" },
    { ...readCall, method: "tools/run" }, { ...readCall, jsonrpc: "1.0" }, rpc("tools/call", []),
    rpc("tools/call", { name: "fixture_read", arguments: { ...target, action: "write" } }),
    rpc("tools/call", { name: "fixture_read", arguments: { target: ["sample"] } }),
    rpc("tools/call", { name: "fixture_read", arguments: { target: "alternate" } }),
    rpc("tools/call", { name: "fixture_new", arguments: target }),
    rpc("tools/call", { name: "fixture_write", arguments: target }),
    rpc("tools/call", { name: "fixture_write", arguments: { ...target, value: "caller-secret" } }),
    rpc("tools/call", { name: "fixture_read", arguments: target, _meta: { target: "other" } }),
    rpc("tools/call", { name: "fixture_read", arguments: target, _meta: { "openai/readOnly": "false" } }),
    rpc("tools/call", { name: "fixture_read", arguments: target, task: {} }),
    JSON.stringify(readCall).replace('"target"', '"target":"other","t\\u0061rget"'),
    JSON.stringify(readCall) + " ".repeat(16384),
  ]) assert.ok((await json(body)).error);
  for (const headers of [
    { "MCP-Protocol-Version": "unknown" }, { "Content-Type": "text/plain" },
    { "MCP-Method": "tools/list" }, { "MCP-Name": "fixture_write" },
  ]) {
    const response = await send(readCall, headers);
    assert.ok(response.status >= 400 || JSON.parse(await response.text()).error);
  }
  assert.deepEqual(dispatches, []);
});

test("redirects, errors, changed results and extra bytes are never relayed or retried", async () => {
  for (const respond of [
    () => Response.redirect("https://other.invalid/leak"),
    () => new Response("leak", { status: 401, headers: { "WWW-Authenticate": "leak" } }),
    () => Response.json({ ...wire("sample"), id: 2 }),
    () => Response.json({ ...wire("sample"), leak: "leak" }),
    () => Response.json(wire("simulated")), () => Response.json(wire("a".repeat(1024))),
    () => new Response(JSON.stringify(wire("sample"))), () => { throw Error("leak"); },
  ]) {
    const { send, calls, reasons } = harness([read], respond);
    const response = await send(readCall);
    assert.deepEqual(reasons, ["backend_failure"]);
    assert.equal(calls.length, 1);
    assert.equal(response.headers.has("Location"), false);
    assert.equal(response.headers.has("WWW-Authenticate"), false);
    assert.deepEqual(await response.json(), {
      jsonrpc: "2.0", id: "client-id", error: { code: -32603, message: "Backend unavailable" },
    });
  }
});

test("rechecks after the body arrives and before releasing a delayed result", async () => {
  const before = harness([read]);
  before.access.recheck = () => { throw Error("revoked"); };
  await assert.rejects(before.send(readCall), /revoked/);
  assert.deepEqual(before.dispatches, []);
  const after = harness([read], () => {
    after.access.recheck = () => { throw Error("revoked"); };
    return Response.json(wire("sample"));
  });
  await assert.rejects(after.send(readCall), /revoked/);
  assert.equal(after.calls.length, 1);
});

test("only an authorized call obtains a fresh internal assertion and rechecks before dispatch", async () => {
  const { calls, dispatches, access, identity, send, json, reasons } = harness([read]);
  let issued = 0;
  identity.getToken = async () => "gateway.proof." + ++issued;
  await send(rpc("tools/list"));
  await send(writeCall);
  assert.equal(issued, 0);
  assert.deepEqual(reasons, ["backend_denied"]);
  await send(readCall);
  await send(readCall);
  assert.deepEqual(calls.map(call => call.headers.get("X-Scope-Ferry-Identity")), ["gateway.proof.1", "gateway.proof.2"]);
  identity.getToken = async () => { throw Error("private-claim"); };
  const failed = await json(readCall);
  assert.equal(failed.error.code, -32603);
  assert.doesNotMatch(JSON.stringify(failed), /private-claim/);
  identity.getToken = async () => "invalid";
  assert.equal((await json(readCall)).error.code, -32603);
  identity.getToken = async () => {
    access.recheck = () => { throw Error("revoked"); };
    return "gateway.proof.late";
  };
  await assert.rejects(send(readCall), /revoked/);
  assert.deepEqual(reasons, ["backend_denied", "backend_failure", "backend_failure"]);
  assert.equal(dispatches.length, 2);
  assert.equal(calls.length, 2);
});

test("Codex thread metadata is call-only and never selects a grant or reaches the backend", async () => {
  const { calls, dispatches, json } = harness([read]);
  const threadId = "01234567-89ab-7cde-8123-456789abcdef";
  const marker = { threadId, progressToken: 987654321 };
  const invoke = (_meta: object) => rpc("tools/call", { name: "fixture_read", arguments: { target: "sample" }, _meta });
  assert.deepEqual(await json(invoke(marker)), { jsonrpc: "2.0", id: "client-id", result: result("sample") });
  assert.ok(calls[0]);
  assert.equal(await calls[0].text(), JSON.stringify({ ...readCall, id: 1 }));
  assert.doesNotMatch(JSON.stringify([...calls[0].headers]), new RegExp(threadId + "|" + marker.progressToken));
  for (const fields of [
    { threadId: {} }, { threadId: "other" }, { threadId: threadId + "\n" }, { progressToken: "" },
    { progressToken: "x".repeat(129) }, { progressToken: 1.5 }, { progressToken: Number.MAX_SAFE_INTEGER + 1 },
    { account: "other" }, { profileId: "other" }, { tenant: "other" },
  ]) {
    const response = await json(invoke({ ...marker, ...fields }));
    assert.equal(response.error.code, -32602);
    assert.ok(!JSON.stringify(response).includes(threadId));
  }
  assert.equal((await json(rpc("tools/list", { _meta: marker }))).error.code, -32602);
  assert.deepEqual(dispatches, ["fixture.read"]);
});
