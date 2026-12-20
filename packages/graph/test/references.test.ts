import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead, type ReadContract } from "../src/contracts.ts";
import { referencePattern } from "../src/references.ts";
import { MailReader, pageExpiry, type GraphGrant, type CursorStore } from "../src/transport.ts";

const spec = {
  op: "fixture.lists", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: {},
  scope: "Fixture.Read", version: "v1.0", method: "GET", target: "me", path: "/me/lists",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page", fields: { id: "id", name: "string" },
  produces: { field: "id", kind: "fixture.list" },
} as const;
const lists = defineRead(spec);
const listId = { kind: "fixture.list", from: [spec.op] } as const;
const rows = defineRead({
  ...spec, op: "fixture.rows", path: "/me/lists/{list}/rows", args: { listId: "id" }, ids: { list: "listId" },
  example: { listId: "a" }, consumes: { listId }, produces: { field: "id", kind: "fixture.row" },
});
const rowId = { kind: "fixture.row", from: ["fixture.rows"], parents: ["listId"] } as const;
const single = {
  ...spec, op: "fixture.detail", path: "/me/lists/{list}/rows/{row}", paging: "single",
  args: { listId: "id", rowId: "id" }, ids: { list: "listId", row: "rowId" }, example: { listId: "a", rowId: "b" },
  consumes: { listId, rowId }, produces: undefined,
} as const;
const detail = defineRead(single);
const global = defineRead({
  ...single, op: "fixture.global", path: "/planner/rows/{row}", target: "planner", args: { rowId: "id" },
  ids: { row: "rowId" }, example: { rowId: "b" },
  consumes: { rowId: { kind: "fixture.row", from: ["fixture.rows", "fixture.assigned"], global: true } },
});

function fixture(t: TestContext, contracts: readonly ReadContract[] = [lists, rows, detail, global]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = { exec(query: string, ...params: (string | number)[]) { return db.prepare(query).all(...params); } };
  const saved = new Map<string, string>();
  const store: CursorStore = {
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expiry, check) {
      const key = String(saved.size + 1).padStart(43, "x");
      check();
      saved.set(key, value);
      return key;
    },
  };
  let dispatches = 0;
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first",
    generation: 1, revision: 1, rev: "current", policyVersion: "v1", rights: contracts.map(c => c.right),
    recheck() {},
    async dispatch(_, prepare) { dispatches++; return prepare("synthetic")(); },
  };
  const urls: string[] = [];
  const item = { id: "rawRow", name: "content" };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    urls.push(request.url);
    const { pathname } = new URL(request.url);
    if (pathname.endsWith("/lists")) return Response.json({
      value: [{ id: "rawA", name: "content" }, { id: "rawB", name: "content" }],
      "@odata.nextLink": request.url.includes("&$skip=2") ? request.url.replace("&$skip=2", "&$skip=4") : request.url + "&$skip=2",
    });
    if (pathname.endsWith("/rows")) return Response.json({ value: [item] });
    return Response.json(item);
  });
  const reader = new MailReader(() => store, sql, contracts);
  return { reader, grant, saved, urls, store, count: () => dispatches };
}

test("a protected page stores one ID set and a distinct continuation, never row content", async t => {
  const { grant, reader, saved, urls } = fixture(t);
  const page = await reader.read(grant, spec.op, {});
  assert.equal(saved.size, 2);
  const [a, b] = page.items.map(row => String(row.id));
  assert.ok(a && b && page.cursor);
  assert.match(a, referencePattern);
  assert.notEqual(a, b);
  assert.doesNotMatch(JSON.stringify(page), /raw/);
  assert.doesNotMatch([...saved.values()].join(), /content/);
  const [key, suffix] = a.slice(4).split(".");
  assert.ok(key && suffix);
  const invalid = { code: "invalid_arguments" };
  for (const arg of ["rawA", b + "/1", "ref_" + key + ".1", "ref_" + page.cursor + "." + suffix,
    "ref_" + key + "." + (suffix[0] === "a" ? "b" : "a") + suffix.slice(1), rows.operation.example.listId]) {
    await assert.rejects(reader.read(grant, "fixture.rows", { listId: arg }), invalid);
  }
  await assert.rejects(reader.read(grant, spec.op, {}, key), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, "fixture.global", { rowId: a }), invalid);
  for (const changes of [{ identity: { tid: "tenant", oid: "other" } }, { clientId: "other" },
    { lineage: "other" }, { policyVersion: "v2" }, { generation: 2 }, { rev: "changed" }, { revision: 2 }]) {
    await assert.rejects(reader.read({ ...grant, ...changes }, "fixture.rows", { listId: a }), invalid);
  }
  assert.equal(urls.length, 1);
  await reader.read(grant, "fixture.rows", { listId: b });
  assert.match(urls[1] ?? "", /\/lists\/rawB\/rows/);
});

test("parent substitution and stale upstream rights fail before dispatch, including globally keyed rows", async t => {
  const { grant, reader, count } = fixture(t);
  const [a, b] = (await reader.read(grant, spec.op, {})).items.map(item => item.id);
  const row = (await reader.read(grant, "fixture.rows", { listId: a })).items[0]?.id;
  await assert.rejects(reader.read(grant, single.op, { listId: b, rowId: row }), { code: "invalid_arguments" });
  for (const change of [[], [{ ...lists.right, revision: "2" }], [{ ...lists.right, limits: "changed" }],
    [{ ...lists.right, scopes: ["Other.Read"] }], [{ ...lists.right, effect: "write" }]]) {
    const rights = [...change, rows.right, global.right];
    await assert.rejects(reader.read({ ...grant, rights }, "fixture.global", { rowId: row }), { code: "unavailable" });
  }
  assert.equal(count(), 2);
  const actual = await reader.read(grant, single.op, { listId: a, rowId: row });
  assert.deepEqual(actual.items, [{ id: row, name: "content" }]);
  assert.deepEqual(await reader.read(grant, "fixture.global", { rowId: row }), actual);
  assert.throws(() => defineRead({ ...single, consumes: { rowId: { ...rowId, global: true } } }));
  assert.throws(() => defineRead({ ...spec, produces: { field: "name", kind: "fixture.list" } }));
});

test("a derived proof cannot outlive any ancestor even across renewal or deferred change dispatch", async t => {
  const { grant, reader, urls } = fixture(t);
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const list = (await reader.read(grant, spec.op, {})).items[0]?.id;
  now += 590_000;
  const row = (await reader.read(grant, "fixture.rows", { listId: list })).items[0]?.id;
  const input = { listId: list, rowId: row };
  const proof = await reader.resolveChange(grant, single.consumes, input);
  assert.deepEqual(proof.args, { listId: "rawA", rowId: "rawRow" });
  assert.equal(proof.expiresAt, now + 10_000);
  proof.recheck();
  grant.dispatch = async (_, prepare) => {
    now += 10_000;
    return prepare("synthetic")();
  };
  const invalid = { code: "invalid_arguments" };
  await assert.rejects(reader.read(grant, "fixture.global", { rowId: row }), invalid);
  assert.throws(proof.recheck, invalid);
  await assert.rejects(reader.resolveChange(grant, single.consumes, input), invalid);
  assert.equal(urls.length, 2);
});

test("producer prerequisites are frozen and derive only from the sealed input contract", () => {
  assert.equal(lists.right.requiresAny, undefined);
  assert.deepEqual(detail.right.requiresAny, [["fixture.lists"], ["fixture.rows"]]);
  assert.deepEqual(global.right.requiresAny, [["fixture.rows", "fixture.assigned"]]);
  assert.ok(Object.isFrozen(global.right.requiresAny));
  assert.ok(Object.isFrozen(global.right.requiresAny?.[0]));
  const input = { kind: "fixture.row", from: ["fixture.rows"], parents: ["listId"] };
  const fixed = defineRead({ ...single, consumes: { listId, rowId: input } });
  input.from.push("late.addition");
  assert.deepEqual(fixed.right.requiresAny, detail.right.requiresAny);
  assert.equal(fixed.right.limits, detail.right.limits);
  assert.notEqual(defineRead({ ...single, consumes: { listId, rowId: input } }).right.limits, fixed.right.limits);
});

test("continued pages, protected IDs and derived child references share the original deadline", async t => {
  const { grant, reader, saved } = fixture(t);
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const deadline = now + 600_000;
  const first = await reader.read(grant, spec.op, {});
  now = deadline - 100;
  const second = await reader.read(grant, spec.op, {}, first.cursor);
  assert.equal(pageExpiry(second), deadline);
  const child = await reader.read(grant, "fixture.rows", { listId: second.items[0]?.id });
  assert.equal(pageExpiry(child), deadline);
  assert.equal(saved.size, 5);
  for (const item of saved.values()) assert.equal(JSON.parse(item).expiresAt, deadline);
  now = deadline;
  await assert.rejects(reader.read(grant, spec.op, {}, second.cursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, "fixture.global", { rowId: child.items[0]?.id }), { code: "invalid_arguments" });
});

for (const kind of ["reference", "cursor"]) {
  for (const when of ["before", "after"]) {
    test("expiry " + when + " asynchronous " + kind + " commit suppresses further issuance and release", async t => {
      const { grant, reader, saved, store } = fixture(t);
      let now = Date.now();
      t.mock.method(Date, "now", () => now);
      const deadline = now + 600_000;
      const page = await reader.read(grant, spec.op, {});
      now = deadline - 100;
      const put = store.put;
      store.put = async (lineage, value, expiresAt, check) => {
        assert.equal(expiresAt, deadline);
        assert.equal(JSON.parse(value).expiresAt, deadline);
        const target = (JSON.parse(value).type === "graph-reference-v1") === (kind === "reference");
        if (target && when === "before") now = deadline;
        const key = await put(lineage, value, expiresAt, check);
        if (target && when === "after") now = deadline;
        return key;
      };
      await assert.rejects(reader.read(grant, spec.op, {}, page.cursor), { code: "invalid_cursor" });
      assert.equal(saved.size, 2 + Number(kind === "cursor") + Number(when === "after"));
    });
  }
}

test("an outer search cursor may shorten but never extend all inner capabilities", async t => {
  const { grant, reader, saved, urls } = fixture(t);
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const deadline = now + 1000;
  for (const invalid of [now, NaN, -Infinity, deadline + 0.5]) {
    await assert.rejects(reader.read(grant, spec.op, {}, undefined, undefined, invalid), { code: "invalid_cursor" });
  }
  assert.equal(urls.length, 0);
  const original = await reader.read(grant, spec.op, {});
  const page = await reader.read(grant, spec.op, {}, original.cursor, undefined, deadline);
  assert.equal(pageExpiry(page), deadline);
  assert.equal(reader.pageExpiry(page), deadline);
  for (const value of [...saved.values()].slice(2)) assert.equal(JSON.parse(value).expiresAt, deadline);
  now = deadline;
  await assert.rejects(reader.read(grant, spec.op, {}, page.cursor, undefined, now + 600_000), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, "fixture.rows", { listId: page.items[0]?.id }), { code: "invalid_arguments" });
  assert.equal(urls.length, 2);
});
