import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { MailReader, type GraphGrant } from "../src/transport.ts";
import { defineRead } from "../src/contracts.ts";
import { workbookDigest } from "../src/workbook.ts";

const base = {
  op: "fixture.items", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: {},
  scope: "Files.Read", version: "v1.0", method: "GET", target: "me", path: "/me/drives",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page", fields: { id: "driveId" },
} as const;
const driveId = "b!local";
const driveItemId = "book";
const file = {
  id: driveItemId, name: "Local.xlsx", file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  parentReference: { driveId, id: "folder" }, eTag: '"version-1"',
};
const driveRule = { kind: "files.drive", from: ["files.drives.list"] } as const;
const children = {
  ...base, op: "files.drive.root.children.list", path: "/drives/{drive-id}/root/children", target: "drives",
  args: { driveId: "driveId" }, ids: { "drive-id": "driveId" }, example: { driveId }, fields: { id: "driveItemId" },
  consumes: { driveId: driveRule }, produces: { field: "id", kind: "files.driveItem" },
  matchArgs: { "parentReference.driveId": "driveId" }, localItem: true, workbookEvidence: true,
} as const;

test("only local versioned xlsx files receive a location-bound snapshot", () => {
  const digest = workbookDigest(file);
  assert.ok(digest);
  assert.equal(digest.length, 43);
  for (const bad of [{ id: "" }, { package: {} }, { remoteItem: {} }, { folder: {} }, { file: { mimeType: "text/plain" } },
    { name: "book.xls" }, { name: "book.xlsx.exe" }, { name: "sub/book.xlsx" }, { eTag: null }, { eTag: "" },
    { parentReference: { driveId } }]) assert.equal(workbookDigest({ ...file, ...bad }), undefined);
  for (const change of [{ id: "other" }, { eTag: "version2" }, { name: "renamed.xlsx" },
    { parentReference: { driveId: "b!other", id: "folder" } }, { parentReference: { driveId, id: "other" } }]) {
    assert.notEqual(workbookDigest({ ...file, ...change }), digest);
  }
  const step = defineRead(children).plan({ driveId });
  assert.equal(step.url.searchParams.get("$select"), "id,parentReference,remoteItem,name,file,folder,eTag,package");
  assert.deepEqual(step.project(file), { id: driveItemId });
  assert.throws(() => defineRead({ ...children, localItem: undefined }));
  assert.throws(() => defineRead({ ...children, fields: { id: "driveItemId", eTag: "string" } }));
});

const drive = defineRead({ ...base, op: "files.drives.list", ownDrive: true,
  produces: { field: "id", kind: "files.drive" } });
const entries = defineRead(children);
const worksheet = {
  ...base, workbook: true, scope: "Files.ReadWrite", op: "fixture.worksheets", documentation: "workbook-list-worksheets",
  path: "/me/drive/items/{driveItem-id}/workbook/worksheets", ids: { "driveItem-id": "driveItemId" },
  args: { driveId: "driveId", driveItemId: "driveItemId" }, example: { driveId, driveItemId }, fields: { name: "string" },
  consumes: { driveId: driveRule, driveItemId: { kind: "files.driveItem", from: [children.op], parents: ["driveId"] } },
} as const;
const sheets = defineRead(worksheet);
const root = "https://graph.microsoft.com/v1.0/me/drive/items/book";
const expected = root + "?%24select=id%2Cname%2Cfile%2Cfolder%2CremoteItem%2CparentReference%2CeTag%2Cpackage%2CcTag";
const meta = { ...file, cTag: "content-v1" };
const session = "cluster=opaque-session&session=abc%2B123";

async function fixture(t: TestContext, driveType = "business", item = file) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const reads = [drive, entries, sheets];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(c => c.right),
    recheck() {},
    async dispatch(id, prepare) {
      const start = prepare("synthetic");
      this.recheck();
      if (calls.length >= 2) assert.equal(id, worksheet.op);
      const before = calls.length;
      const pending = start();
      assert.equal(calls.length, before + 1);
      const result = await pending;
      this.recheck();
      return result;
    },
  };
  const responses = [
    () => Response.json({ value: [{ id: driveId, owner: { user: { id: grant.identity.oid } }, driveType }] }),
    () => Response.json({ value: [item] }),
    () => Response.json(meta),
    () => Response.json({ id: session, persistChanges: false }, { status: 201 }),
    () => Response.json({ value: [{ name: "Sheet", secret: "hidden" }] }),
    () => new Response(null, { status: 204 }),
    () => Response.json(meta),
  ];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const selected = (await reader.read(grant, drive.operation.op, {})).items[0]?.id;
  const book = (await reader.read(grant, children.op, { driveId: selected })).items[0]?.id;
  const args = { driveId: selected, driveItemId: book };
  return { reader, grant, args, calls, saved, responses, run: () => reader.read(grant, worksheet.op, args) };
}

test("one isolated non-persistent workbook read binds all five requests to the same verified file", async t => {
  const { calls, run, saved } = await fixture(t);
  assert.deepEqual(await run(), { items: [{ name: "Sheet" }], complete: true });
  assert.deepEqual(calls.slice(2).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
    ["GET", expected, null], ["POST", root + "/workbook/createSession", null],
    ["GET", root + "/workbook/worksheets?%24select=name&%24top=5", session],
    ["POST", root + "/workbook/closeSession", session], ["GET", expected, null],
  ]);
  assert.equal(await calls[3]?.text(), '{"persistChanges":false}');
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  assert.doesNotMatch([...saved.values()].join(), /opaque-session|content-v1|version-1|Local.xlsx|folder/);
  assert.doesNotMatch(sheets.operation.js, /cursor/);
  assert.equal(JSON.parse(sheets.transport.preconditions).workbookHelpers.length, 3);
  assert.throws(() => defineRead({ ...worksheet, scope: "Files.Read" }));
  assert.throws(() => defineRead({ ...worksheet, workbook: undefined }));
  assert.throws(() => defineRead({ ...worksheet, path: worksheet.path + "/range" }));
  assert.throws(() => defineRead({ ...worksheet, version: "beta" }));
});

test("a personal drive, a non-workbook, stale rights or raw IDs cannot initiate a session", async t => {
  for (const [type, item] of [["personal", file], ["business", { ...file, name: "book.xlsm" }]] as const) {
    await t.test(type, async t => {
      const { grant, args, reader, calls, run } = await fixture(t, type, item);
      await assert.rejects(run(), { code: "invalid_arguments" });
      await assert.rejects(reader.read(grant, worksheet.op, { ...args, driveId }), { code: "invalid_arguments" });
      await assert.rejects(reader.read({ ...grant, rights: [sheets.right] }, worksheet.op, args), { code: "unavailable" });
      await assert.rejects(reader.read(grant, worksheet.op, args, "x".repeat(43)), { code: "invalid_cursor" });
      assert.equal(calls.length, 2);
    });
  }
});

test("a changed location, file type, version or content tag fails closed before release", async t => {
  const { calls, responses, run } = await fixture(t);
  const normal = [...responses];
  for (const patch of [{ parentReference: { driveId: "b!other", id: "folder" } }, { id: "other" },
    { remoteItem: {} }, { name: "moved.xlsx" }, { eTag: "v2" }, { file: null }, { cTag: undefined }]) {
    responses.splice(0, responses.length, () => Response.json({ ...meta, ...patch }));
    await assert.rejects(run(), { code: "provider_error" });
  }
  assert.ok(calls.every(req => req.method === "GET"));
  for (const patch of [{ cTag: "modified" }, { eTag: "v2" }]) {
    responses.push(...normal.slice(0, 4), () => Response.json({ ...meta, ...patch }));
    await assert.rejects(run(), { code: "provider_error" });
  }
});

test("invalid opens never reach workbook data and failed reads still close their session", async t => {
  const { calls, responses, run } = await fixture(t);
  const normal = [...responses];
  for (const invalid of [
    () => Response.json({ id: session, persistChanges: false }, { status: 202 }),
    () => Response.json({ id: "bad\r\n", persistChanges: false }, { status: 201 }),
    () => Response.redirect("https://example.invalid"),
  ]) {
    responses.splice(0, responses.length, ...normal.slice(0, 1), invalid);
    await assert.rejects(run(), { code: "provider_error" });
  }
  responses.push(...normal.slice(0, 1), () => Response.json({ id: session, persistChanges: true }, { status: 201 }),
    ...normal.slice(3, 4));
  await assert.rejects(run(), { code: "provider_error" });
  assert.ok(!calls.some(req => req.url.includes("/worksheets")));
  for (const read of [() => Response.json({ value: [], "@odata.nextLink": "https://example.invalid" }),
    () => Response.json({ value: [{ name: session }] }), () => new Response(null, { status: 500 })]) {
    responses.push(...normal.slice(0, 2), read, ...normal.slice(3, 4));
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.at(-1)?.url, root + "/workbook/closeSession");
  }
  responses.push(...normal.slice(0, 3), () => Response.json({}));
  await assert.rejects(run(), { code: "provider_error" });
});

test("withdrawal stops the next physical workbook call, including cleanup", async t => {
  const { grant, calls, run } = await fixture(t);
  grant.recheck = () => { if (calls.length >= 4) throw Error("withdrawn"); };
  await assert.rejects(run(), /withdrawn/);
  assert.equal(calls.length, 4);
});

test("a workbook throttle cannot be bypassed to force session cleanup", async t => {
  const { responses, calls, run } = await fixture(t);
  responses[2] = () => new Response(null, { status: 429, headers: { "Retry-After": "60" } });
  await assert.rejects(run(), { code: "throttled" });
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.length, 5);
  assert.ok(calls.at(-1)?.url.includes("/worksheets?"));
});
