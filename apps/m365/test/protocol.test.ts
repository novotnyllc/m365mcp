import assert from "node:assert/strict";
import { test } from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { rights, plan } from "@m365mcp/graph/src/mail.ts";
import type { CursorStore, MailReader } from "@m365mcp/graph/src/transport.ts";
import { mcp } from "../src/mcp.ts";

const url = new URL("https://example.test/mcp");
const account: Grant = {
  identity: { tid: "tenant", oid: "subject", name: "Sam", email: "sam@a.example", nickname: "Example" },
  rev: "revision-one", profileId: "pr_first", lineage: "first", clientId: "client", generation: 1,
  revision: 1, policyVersion: "p", rights, eligible: [{ ...rights[0], status: "on" }],
  recheck() {},
  dispatch() { throw new Error("unexpected dispatch"); },
  approvalLink() { throw new Error("unexpected approval"); },
};
const unused: CursorStore = {
  put() { throw new Error("unexpected write"); },
  get() { throw new Error("unexpected read"); },
};
const noReads: Pick<MailReader, "read"> = { read() { throw new Error("unexpected read"); } };
const headers = {
  Accept: "application/json, text/event-stream", "Content-Type": "application/json",
  "MCP-Protocol-Version": "2025-06-18",
};
const meta = {
  "io.modelcontextprotocol/protocolVersion": "2026-07-28",
  "io.modelcontextprotocol/clientCapabilities": {},
  "io.modelcontextprotocol/clientInfo": { name: "test", version: "1" },
};
function post(body: unknown, extra = {}, grant = account, mail = noReads) {
  const request = new Request(url, {
    method: "POST", headers: { ...headers, ...extra },
    body: typeof body === "string" ? body : JSON.stringify(body),
  });
  return mcp(request, grant, mail, unused);
}
function request(method: string, params = {}) {
  return { jsonrpc: "2.0", id: 1, method, params };
}
function tool(name: string, input: object) {
  return request("tools/call", { name, arguments: input });
}
async function json(res: Promise<Response>, expected = 200) {
  const response = await res;
  assert.equal(response.status, expected);
  assert.match(response.headers.get("cache-control") ?? "", /private, no-store/);
  return JSON.parse(await response.text());
}

test("SDK Streamable HTTP initialization, list, and closed profile with no session", async () => {
  const client = new Client({ name: "test", version: "1" });
  const transport = new StreamableHTTPClientTransport(url, {
    fetch: (input, init) => mcp(new Request(input, init), account, noReads, unused),
  });
  try {
    await client.connect(transport);
    assert.equal(client.getServerVersion()?.name, "m365mcp");
    assert.equal(client.getServerVersion()?.title, "Productivity Connector");
    assert.equal(client.getServerVersion()?.description, "Connect your Microsoft 365 work account.");
    assert.equal(transport.protocolVersion, "2025-11-25");
    assert.equal(transport.sessionId, undefined);
    const { tools } = await client.listTools();
    assert.deepEqual(tools.map(t => t.name), ["get_me", "microsoft365_discover", "microsoft365_execute"]);
    assert.equal(tools[0]?._meta?.["openai/profile"], true);
    assert.equal(tools[2]?.annotations?.destructiveHint, true);
    assert.equal(tools[2]?.annotations?.openWorldHint, true);
    assert.ok(Buffer.byteLength(JSON.stringify(tools)) < 5000);
    const result = await client.callTool({ name: "get_me", arguments: {} });
    assert.deepEqual(result.structuredContent, { id: "pr_first", name: "Sam", nickname: "Example", email: "sam@a.example" });
  } finally {
    await client.close();
  }
});

test("Codex handshake without version header and private read-only listing", async () => {
  const params = {
    protocolVersion: "2025-06-18", clientInfo: { name: "codex-mcp-client", title: "Codex", version: "0.179.0" },
    capabilities: { elicitation: {} },
  };
  const init = new Request(url, {
    method: "POST", headers: { Accept: headers.Accept, "Content-Type": "application/json" },
    body: JSON.stringify(request("initialize", params)),
  });
  const { result } = await json(mcp(init, account, noReads, unused));
  assert.equal(result.protocolVersion, params.protocolVersion);
  assert.equal(result.capabilities.experimental["codex/tool-catalog-cache"].cacheable, false);
  assert.equal((await post({ jsonrpc: "2.0", method: "notifications/initialized" })).status, 202);
  const list = request("tools/list", { _meta: { "openai/readOnly": true } });
  assert.match(JSON.stringify(await json(post(list))), /mail\.messages/);
  const other = { ...account, rights: [], eligible: [], profileId: "pr_other",
    identity: { tid: "different", oid: "same", name: "<unsafeLabel>\n", nickname: "evil\u202e" } };
  assert.doesNotMatch(JSON.stringify(await json(post(list, {}, other))), /sam@|mail\.messages|unsafeLabel|evil/);
  const profile = await json(post(tool("get_me", {}), {}, other));
  assert.deepEqual(profile.result.structuredContent, { id: "pr_other" });
});

test("per-request negotiation and header/body consistency", async () => {
  const version = { "MCP-Protocol-Version": "2026-07-28" };
  for (const method of ["server/discover", "tools/list", "tools/call"]) {
    const params = method === "tools/call" ? { name: "get_me", arguments: {} } : {};
    const body = request(method, { _meta: meta, ...params });
    const expected = { ...version, "Mcp-Method": method, ...(params.name && { "Mcp-Name": params.name }) };
    const { result } = await json(post(body, expected));
    assert.equal(result.resultType, "complete");
    if (method === "server/discover") {
      const info = result._meta["io.modelcontextprotocol/serverInfo"];
      assert.equal(info.name, "m365mcp");
      assert.equal(info.title, "Productivity Connector");
      assert.equal(info.description, "Connect your Microsoft 365 work account.");
    }
    if (!params.name) {
      assert.equal(result.cacheScope, "private");
      assert.equal(result.ttlMs, 0);
    }
    for (const extra of [version, { ...expected, "Mcp-Name": "other" }, { ...expected, "MCP-Protocol-Version": "2025-06-18" }]) {
      assert.equal((await json(post(body, extra), 400)).error.code, -32020);
    }
  }
  const unsupported = await json(post(request("tools/list"), { "MCP-Protocol-Version": "2999-01-01" }), 400);
  assert.equal(unsupported.error.code, -32022);
  assert.ok(unsupported.error.data.supported.includes("2025-06-18"));
  assert.equal((await post(request("ping"), { Origin: "null" })).status, 403);
  assert.equal((await post(request("ping"), { Accept: "application/json" })).status, 406);
  assert.equal((await post(request("ping"), { "Content-Type": "text/plain" })).status, 415);
});

test("closed inputs and matching revision precede all workload reads", async () => {
  const args = { rev: account.rev, op: "mail.search", args: { query: "invoice" } };
  const execute = (input: object) => tool("microsoft365_execute", input);
  for (const body of [
    [execute(args)], { ...execute(args), account: "other" }, request("tools/list", { tenant: "other" }),
    request("tools/call", { name: "get_me", account: "other" }),
    request("tools/list", { _meta: { grant: "other" } }),
    '{"jsonrpc":"2.0","id":1,"method":"ping","meth\\u006fd":"tools/list"}',
  ]) await json(post(body), 400);
  for (const body of [
    tool("get_me", { account: "other" }), tool("microsoft365_discover", { op: "mail.get", topic: "mail.messages" }),
    execute({ ...args, profileId: "pr_other" }), execute({ ...args, code: "x", reads: [] }),
    execute({ ...args, intent: "send" }), execute({ ...args, rev: "sibling" }),
    execute({ rev: account.rev, code: "x", reads: [] }), execute({ ...args, cursor: "short" }),
  ]) assert.equal((await json(post(body))).result.isError, true);
  const mail: Pick<MailReader, "read"> = {
    async read(grant, op, input) {
      assert.equal(grant, account);
      plan(op, input);
      return { items: [], complete: true };
    },
  };
  const extra = execute({ ...args, args: JSON.parse('{"query":"invoice","__proto__":{}}') });
  assert.equal((await json(post(extra, {}, account, mail))).result.isError, true);
  const result = await json(post(execute(args), {}, account, mail));
  assert.deepEqual(JSON.parse(result.result.content[0].text), { items: [], complete: true });
  let active = true;
  const withdrawn = { ...account, recheck() { if (!active) throw Error("withdrawn"); } };
  await assert.rejects(post(execute(args), {}, withdrawn, {
    async read() { active = false; return { items: [{ body: "late" }], complete: true }; },
  }), /withdrawn/);
});

test("display snapshots change independently of profile identity and never route a request", async () => {
  const revised = {
    ...account, generation: 2, rev: "new-revision",
    identity: { ...account.identity, name: "新".repeat(80), nickname: "組".repeat(80), email: "a@b.example" },
  };
  const result = await json(post(tool("get_me", {}), {}, revised));
  assert.deepEqual(result.result.structuredContent, {
    id: account.profileId, name: revised.identity.name, nickname: revised.identity.nickname, email: revised.identity.email,
  });
  const list = await json(post(request("tools/list"), {}, revised));
  assert.ok(Buffer.byteLength(JSON.stringify(list)) < 5000);
  assert.ok(list.result.tools[1].description.includes(revised.identity.nickname));
  assert.doesNotMatch(JSON.stringify(list), /sam@|pr_first|new-revision/);
  const stale = await json(post(tool("microsoft365_execute", {
    op: "mail.list", args: {}, rev: account.rev,
  }), {}, revised));
  assert.equal(stale.result.isError, true);
});

test("Codex call metadata is bounded, ignored and absent from every profile response", async () => {
  const threadId = "01234567-89ab-7cde-8123-456789abcdef";
  const marker = { threadId, progressToken: 987654321 };
  const invoke = (_meta: object) => request("tools/call", { name: "get_me", arguments: {}, _meta });
  const sibling = {
    ...account, lineage: "second", profileId: "pr_second", identity: { tid: "other", oid: "other", name: "Sam" },
  };
  for (const grant of [account, sibling, account]) {
    const response = await json(post(invoke(marker), {}, grant));
    assert.equal(response.result.structuredContent.id, grant.profileId);
    assert.deepEqual(response, await json(post(tool("get_me", {}), {}, grant)));
  }
  for (const fields of [
    { threadId: "other" }, { threadId: {} }, { threadId: threadId + "\n" },
    { progressToken: "x".repeat(129) }, { progressToken: 1.1 }, { progressToken: {} },
    { account: "other" }, { profileId: "pr_second" }, { tenant: "other" },
  ]) {
    const response = await json(post(invoke({ ...marker, ...fields })), 400);
    assert.equal(response.error.code, -32602);
    assert.ok(!JSON.stringify(response).includes(threadId));
  }
  assert.equal((await json(post(request("tools/list", { _meta: marker })), 400)).error.code, -32602);
  const legacyList = request("tools/list", { _meta: { progressToken: 7 } });
  const first = await json(post(legacyList));
  const second = await json(post(legacyList, {}, sibling));
  assert.match(first.result.tools[1].description, /sam@a.example/);
  assert.doesNotMatch(second.result.tools[1].description, /sam@a.example/);
});
