import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead, type ReadSpec, type ReadContract } from "../src/contracts.ts";
import { extraReads } from "../src/registry.ts";
import { rights } from "../src/mail.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";

const args = { listId: "A=", title: "Pat's list & others" };
const list = {
  op: "fixture.list", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: args,
  scope: "Fixture.Read", version: "beta", method: "GET", target: "me", path: "/me/lists/{list-id}/rows",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page",
  fields: { id: "id", metadata: { nullable: { name: "string" } }, values: [{ n: "number", ok: "boolean" }] },
  args: { listId: "id", title: "text" }, ids: { "list-id": "listId" }, filter: { field: "title", op: "eq", arg: "title" },
} as const satisfies ReadSpec;
const search = {
  op: "fixture.find", topic: list.topic, source: list.source, revision: "1", effect: "read",
  label: list.label, terms: "find", description: "Find matches.", example: { term: "a" },
  scope: list.scope, version: "v1.0", method: "POST", target: "me", path: "/me/find",
  operationId: "fixture.Find", documentation: "fixture-find", paging: "single", fields: { count: "number" },
  args: { term: "text" }, body: { searchText: "term" }, sideEffectFree: "This fixture only counts matches.",
} as const satisfies ReadSpec;
const cursor = "abcdefghijklmnopqrstuvwxyz";
const row = { id: "R", metadata: { name: "N" }, values: [{ n: 1, ok: true }] };

function fixture(t: TestContext, contract: ReadContract, respond: (request: Request) => Response) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = { exec(query: string, ...params: (string | number)[]) { return db.prepare(query).all(...params); } };
  const calls: Request[] = [];
  let record: string | undefined;
  const store = {
    async get() { return record; },
    async put(_: string, value: string) { record = value; return cursor; },
  };
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first",
    generation: 1, revision: 1, rev: "current", policyVersion: "v1", rights: [contract.right],
    recheck() {},
    async dispatch(id, prepare) {
      assert.equal(id, contract.operation.op);
      const start = prepare("synthetic");
      this.recheck();
      const before = calls.length;
      const pending = start();
      assert.equal(calls.length, before + 1);
      const result = await pending;
      this.recheck();
      return result;
    },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => { calls.push(request); return respond(request); });
  const open = (reads?: readonly ReadContract[]) => new MailReader(() => store, sql, reads);
  return { open, grant, calls, reader: open([contract]) };
}

test("typed beta page preserves only declared nested fields and exact bound continuation", async t => {
  const contract = defineRead(list);
  const { grant, reader, calls } = fixture(t, contract, request => Response.json(
    request.url.includes("$skip") ? { value: [{ ...row, metadata: null }] } : {
      value: [{ ...row, extra: "PRIVATE", metadata: { ...row.metadata, extra: "PRIVATE" },
        values: [{ ...row.values[0], extra: "PRIVATE" }] }],
      "@odata.nextLink": request.url + "&$skip=3",
    }));
  assert.equal(contract.operation.right, contract.right.id);
  assert.equal(contract.operation.args.additionalProperties, false);
  assert.match(contract.operation.js, /Array<\{n:number,ok:boolean\}>/);
  assert.equal(contract.transport.operationId, list.operationId);
  assert.equal(contract.transport.authority, list.op);
  const page = await reader.read(grant, list.op, args);
  assert.deepEqual(page, { items: [row], complete: false, cursor });
  const first = calls[0];
  assert.ok(first);
  assert.equal(first.method, "GET");
  assert.equal(first.redirect, "manual");
  assert.equal(first.headers.get("Prefer"), null);
  const url = new URL(first.url);
  assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/beta/me/lists/A%3D/rows");
  assert.deepEqual(Object.fromEntries(url.searchParams), {
    $top: "5", $select: "id,metadata,values", $filter: "title eq 'Pat''s list & others'",
  });
  await assert.rejects(reader.read(grant, list.op, { ...args, listId: "B" }, cursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read({ ...grant, rev: "prior" }, list.op, args, cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 1);
  assert.deepEqual(await reader.read(grant, list.op, args, cursor), { items: [{ ...row, metadata: null }], complete: true });
  assert.equal(calls[1]?.url, first.url + "&$skip=3");
});

test("registered read-only POST sends only the specified JSON fields, with no alternate request on error", async t => {
  let response = Response.json({ count: 3, private: "PRIVATE" });
  const { grant, reader, calls } = fixture(t, defineRead(search), () => response);
  assert.deepEqual(await reader.read(grant, search.op, search.example), { items: [{ count: 3 }], complete: true });
  const call = calls[0];
  assert.ok(call);
  assert.equal(call.url, "https://graph.microsoft.com/v1.0/me/find");
  assert.equal(call.method, "POST");
  assert.equal(call.redirect, "manual");
  assert.equal(call.headers.get("Authorization"), "Bearer synthetic");
  assert.equal(call.headers.get("Content-Type"), "application/json");
  assert.equal(call.headers.get("Prefer"), null);
  assert.deepEqual(await call.json(), { searchText: "a" });
  await assert.rejects(reader.read(grant, search.op, search.example, cursor), { code: "invalid_cursor" });
  response = Response.json({ count: 1, "@odata.nextLink": call.url });
  await assert.rejects(reader.read(grant, search.op, search.example), { code: "provider_error" });
  response = Response.redirect("https://elsewhere.test");
  await assert.rejects(reader.read(grant, search.op, search.example), { code: "provider_error" });
  assert.equal(calls.length, 3);
});

test("contract evidence, effect, local revision, target and scope are checked before dispatch", async t => {
  const contract = defineRead(list);
  const { open, grant, reader, calls } = fixture(t, contract, () => Response.json({}));
  assert.equal(extraReads.length, 0);
  assert.throws(() => open([contract, contract]), /Duplicate/);
  assert.throws(() => open([{ ...contract }]), /Untrusted/);
  assert.throws(() => open([defineRead({ ...list, op: "mail.list" })]), /Duplicate/);
  await assert.rejects(open().read(grant, list.op, args), { code: "unavailable" });
  const { right } = contract;
  const otherTarget = defineRead({ ...list, target: "groups", path: "/groups/{list-id}/rows" });
  for (const allowed of [rights, [], [{ ...right, scopes: ["Mail.Read"] }], [{ ...right, revision: "2" }],
    [{ ...right, effect: "write" }], [{ ...right, limits: undefined }], [otherTarget.right]]) {
    await assert.rejects(reader.read({ ...grant, rights: allowed }, list.op, args), { code: "unavailable" });
  }
  for (const change of [{ listId: ".." }, { listId: "a/b" }, { listId: "%2f" }, { version: "v1.0" }, { path: "/me" },
    { account: "other" }, { $filter: "raw" }, { $expand: "*" }, { title: null }, { limit: 11 }]) {
    await assert.rejects(reader.read(grant, list.op, { ...args, ...change }), { code: "invalid_arguments" });
  }
  const aborted = AbortSignal.abort();
  await assert.rejects(reader.read(grant, list.op, args, undefined, aborted), { name: "AbortError" });
  assert.equal(calls.length, 0);
});

test("unsafe descriptors fail at registration and changed response types cannot escape", async t => {
  for (const change of [{ path: "https://example.test/v1.0/me" }, { path: "/me/../users/{list-id}" },
    { path: list.path + "?custom=1" }, { version: "stable" }, { effect: "write" }, { method: "PATCH" },
    { args: { ...list.args, listId: "text" } }, { ids: {} }, { fields: { "@odata.nextLink": "string" } },
    { filter: { ...list.filter, field: "title or true" } }]) {
    assert.throws(() => defineRead(JSON.parse(JSON.stringify({ ...list, ...change }))));
  }
  assert.throws(() => defineRead({ ...search, sideEffectFree: "" }));
  const { reader, grant, calls } = fixture(t, defineRead(list), () =>
    Response.json({ value: [{ ...row, values: [{ n: "PRIVATE", ok: true }] }] }));
  await assert.rejects(reader.read(grant, list.op, args), { code: "provider_error" });
  assert.equal(calls.length, 1);
});
