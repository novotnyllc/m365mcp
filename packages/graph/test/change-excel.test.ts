import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../src/change.ts";
import { changes } from "../src/changes/excel.ts";
import { exampleDriveId as drive } from "../src/drive-example.ts";
import { listWorksheets } from "../src/reads/excel.ts";
import { driveRootGet, itemChildren, listDrives, rootByName, rootChildren } from "../src/reads/files.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";

const change = changes[0]!;
const tid = "00000000-0000-4000-8000-000000000001";
const oid = "00000000-0000-4000-8000-000000000002";
const book = {
  id: "01BOOK", name: "Budget.xlsx", createdBy: { user: { id: oid } }, lastModifiedBy: { user: { id: oid } }, size: 100, eTag: '"version1"', cTag: '"content1"',
  file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  parentReference: { driveId: drive, id: "01ROOT", path: "/drive/root:" },
  sharepointIds: { tenantId: tid, siteId: tid, webId: oid, listId: tid },
};
const sheet = { id: "{" + oid + "}", name: "Sheet1", visibility: "Visible" };
const cell = { address: "Sheet1!B2", cellCount: 1, rowCount: 1, columnCount: 1 };
const content = "Please review this total.";
const payload = { cellAddress: cell.address, content, contentType: "plain" };
const receipt = { ...payload, id: "{" + tid + "}", mentions: [], richContent: "" };

async function fixture(t: TestContext, listed = book, action = change, nested = false, owner = oid, named = false) {
  const needsSheet = !named || action === change;
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const reads = [listDrives, ...(named ? [driveRootGet, rootByName] : [rootChildren]),
    ...(needsSheet ? [listWorksheets] : []), ...(nested ? [itemChildren] : [])];
  const saved = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, verify) {
      verify();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const calls: Request[] = [];
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "app", lineage: "first", generation: 1, revision: 1, rev: "current",
    policyVersion: "v1", rights: [...reads.map(r => r.right), action.right],
    recheck() {},
    async dispatch(id, prepare) {
      if (calls.length >= (named || nested ? 3 : 2) + (needsSheet ? 5 : 0)) assert.equal(id, action.right.id);
      const start = prepare("synthetic");
      this.recheck();
      return start();
    },
  };
  const pending: (Response | Error)[] = [
    Response.json({ value: [{ id: drive, name: "OneDrive", driveType: "business", owner: { user: { id: owner } } }] }),
    ...(nested ? [Response.json({ value: [{ id: "01FOLDER", name: "Finance", size: 100, folder: {},
      sharepointIds: book.sharepointIds, parentReference: { driveId: drive, id: "01ROOT", siteId: tid,
        path: "/drives/" + drive + "/root:" } }] })] : []),
    ...(named ? [Response.json({ id: "01ROOT", root: {}, folder: {}, parentReference: { driveId: drive },
      sharepointIds: book.sharepointIds }), Response.json(listed)] : [Response.json({ value: [listed] })]),
    ...(needsSheet ? [Response.json(listed),
      Response.json({ id: "session-token", persistChanges: false }, { status: 201 }),
      Response.json({ value: [{ ...sheet, position: 0 }] }), new Response(null, { status: 204 }), Response.json(listed)] : []),
  ];
  t.mock.method(globalThis, "fetch", async (wire: Request) => {
    calls.push(wire);
    const next = pending.shift();
    assert(next);
    if (next instanceof Error) throw next;
    return next;
  });
  const driveId = (await reader.read(grant, listDrives.operation.op, {})).items[0]?.id;
  const child = (await reader.read(grant, named ? driveRootGet.operation.op : rootChildren.operation.op, { driveId })).items[0]?.id;
  const driveItemId = named ? (await reader.read(grant, rootByName.operation.op,
    { driveId, driveItemId: child, name: listed.name })).items[0]?.id : nested ? (await reader.read(grant, itemChildren.operation.op, { driveId, driveItemId: child })).items[0]?.id : child;
  const worksheetId = needsSheet ? (await reader.read(grant, listWorksheets.operation.op, { driveId, driveItemId })).items[0]?.id : undefined;
  const input = { driveId, driveItemId, worksheetId, address: "B2", content };
  const plan = () => change.plan(grant, input, reader);
  const preflight = () => pending.push(...[listed, sheet, cell, listed].map(row => Response.json(row)));
  return { plan, preflight, input, reader, grant, pending, calls };
}

test("one protected Excel cell, reviewed again, grant-bound, echoed and checked by sheet ID", async t => {
  const { plan, preflight, calls, pending } = await fixture(t);
  const initial = plan();
  preflight();
  const approved = await initial.review();
  assert.deepEqual(approved.fields.filter(f => f.label !== "Version").map(f => f.value),
    ["/", "Budget.xlsx", "Sheet1", cell.address, content]);
  assert.match(approved.fields.find(f => f.label === "Version")!.value, /^[A-Za-z0-9_-]{12}$/);
  const confirm = plan();
  preflight();
  assert.deepEqual(await confirm.review(), approved);
  const post = confirm.prepare(approved, "synthetic");
  pending.push(Response.json(receipt, { status: 201 }), Response.json(sheet));
  assert.deepEqual(await post(), { status: "Completed" });
  await assert.rejects(post());
  assert.throws(() => confirm.prepare(approved, "synthetic"));
  const root = "/v1.0/me/drive/items/01BOOK";
  const sheets = root + "/workbook/worksheets/" + encodeURIComponent(sheet.id);
  assert.deepEqual(calls.slice(11).map(r => [r.method, new URL(r.url).pathname]), [
    ["GET", root], ["GET", sheets], ["GET", sheets + "/range(address='B2')"], ["GET", root],
    ["POST", "/beta/me/drive/items/01BOOK/workbook/comments"], ["GET", sheets],
  ]);
  const wire = calls[15]!;
  assert.equal(wire.redirect, "manual");
  assert.equal(wire.headers.has("Workbook-Session-Id"), false);
  assert.equal(wire.headers.has("If-Match"), false);
  assert.deepEqual(await wire.json(), payload);
  assert.equal(new URL(calls[13]!.url).searchParams.get("$select"), "address,rowCount,columnCount,cellCount");
});

test("closed comment contract refuses raw IDs, ranges, rich content, extra fields and missing approval authority", async t => {
  const { input, grant, reader, calls } = await fixture(t);
  const mixed = { excelAction: "comment", method: "PATCH" } as const;
  assert.throws(() => defineChange(mixed));
  for (const extra of [{ driveId: drive }, { worksheetId: sheet.id }, { driveItemId: book.id }, { mentions: [] },
    { cellAddress: "Sheet1!B2" }, { contentType: "rich" }, { address: "B2:D3" }, { address: "XFE1" },
    { address: "A1048577" }, { address: "Other!A1" }, { address: "B2')" }, { content: "@somebody" },
    { content: "a\u202eb" }, { content: "<b>test</b>" }, { content: "a.example" }, { content: "x".repeat(501) }]) {
    assert.throws(() => change.plan(grant, { ...input, ...extra }, reader));
  }
  for (const rights of [grant.rights.slice(0, 3), [{ ...change.right, limits: "other" }],
    [{ ...change.right, scopes: ["Files.Read"] }]]) {
    assert.throws(() => change.plan({ ...grant, rights }, input, reader));
  }
  await assert.rejects(change.plan({ ...grant, rights: [change.right] }, input, reader).review());
  assert.equal(calls.length, 7);
});

test("changed metadata, hidden sheet, mismatched cell, changed approval and revocation stop dispatch", async t => {
  const { plan, preflight, grant, pending, calls } = await fixture(t);
  for (const rows of [[{ ...book, cTag: "changed" }], [book, { ...sheet, visibility: "Hidden" }],
    [book, { ...sheet, id: "{" + tid + "}" }], [book, { ...sheet, name: "Sheet!Other" }],
    [book, sheet, { ...cell, address: "Other!B2" }], [book, sheet, cell, { ...book, eTag: '"changed"' }]]) {
    pending.push(...rows.map(row => Response.json(row)));
    await assert.rejects(plan().review());
    assert.equal(pending.length, 0);
  }
  const step = plan();
  preflight();
  const review = await step.review();
  assert.throws(() => step.prepare({ ...review, fields: [] }, "synthetic"));
  preflight();
  const post = step.prepare(await step.review(), "synthetic");
  grant.recheck = () => { throw new Error("revoked"); };
  await assert.rejects(post(), /revoked/);
  assert(calls.slice(7).every(req => req.method === "GET"));
});

for (const [name, response, expected] of [
  ["wrong cell", { ...receipt, cellAddress: "Other!B2" }, "Unknown"],
  ["mention", { ...receipt, mentions: [{}] }, "Unknown"],
  ["rich content", { ...receipt, richContent: "html" }, "Unknown"],
  ["changed text", { ...receipt, content: "other" }, "Unknown"],
  ["missing ID", { ...receipt, id: undefined }, "Unknown"],
  ["concurrent rename", receipt, "Unknown"],
  ["conflict", 409, "Rejected"], ["ambiguous server failure", 503, "Unknown"],
] as const) {
  test("no replay on " + name, async t => {
    const { plan, preflight, pending, calls } = await fixture(t);
    preflight();
    const step = plan();
    const start = step.prepare(await step.review(), "synthetic");
    pending.push(typeof response === "number" ? new Response(null, { status: response }) :
      Response.json(response, { status: 201 }), Response.json({ ...sheet, name: "Renamed" }));
    assert.deepEqual(await start(), { status: expected, ...(response === 409 && { conflict: true }) });
    await assert.rejects(start());
    assert.equal(calls.slice(7).filter(r => r.method === "POST").length, 1);
  });
}

const added = { ...sheet, id: "{" + tid + "}", position: 1, name: "Forecast" };
const existing = { ...sheet, position: 0 };
const sheets = { value: [existing] };

async function sheetFixture(t: TestContext) {
  const action = changes[1]!;
  const { input, reader, grant, pending, calls } = await fixture(t, book, action);
  const args = { driveId: input.driveId, driveItemId: input.driveItemId, name: added.name };
  const plan = () => action.plan(grant, args, reader);
  const prepare = async () => {
    const step = plan();
    pending.push(Response.json(book), Response.json(sheets), Response.json(book));
    return step.prepare(await step.review(), "synthetic");
  };
  return { input, args, reader, grant, pending, calls, action, plan, prepare };
}

test("create one new blank worksheet, preserve existing tabs and require its own approval", async t => {
  const { input, args, reader, grant, pending, calls, action, prepare } = await sheetFixture(t);
  assert.throws(() => change.plan(grant, input, reader));
  for (const extra of [{ name: "History" }, { name: "A!" }, { name: "aa/b" }, { name: "=SUM()" },
    { name: "A".repeat(32) }, { worksheetId: input.worksheetId }, { position: 2 }, { visibility: "Hidden" }]) {
    assert.throws(() => action.plan(grant, { ...args, ...extra }, reader));
  }
  const start = await prepare();
  pending.push(Response.json(added, { status: 201 }), Response.json({ value: [existing, added] }));
  assert.deepEqual(await start(), { status: "Completed" });
  await assert.rejects(start());
  assert.deepEqual(calls.slice(7).map(r => r.method), ["GET", "GET", "GET", "POST", "GET"]);
  const wire = calls[10]!;
  assert.equal(wire.url, "https://graph.microsoft.com/v1.0/me/drive/items/01BOOK/workbook/worksheets/add");
  assert.deepEqual(await wire.json(), { name: added.name });
  assert.equal(wire.headers.has("Workbook-Session-Id"), false);
});

test("refuse incomplete or conflicting inventory and treat unconfirmed worksheet creation as unknown", async t => {
  const { plan, prepare, pending } = await sheetFixture(t);
  for (const page of [{ ...sheets, "@odata.nextLink": "next" },
    { value: [{ ...existing, name: "forecast" }] }, { value: [{ ...existing, position: 1 }] }]) {
    pending.push(Response.json(book), Response.json(page));
    await assert.rejects(plan().review());
  }
  const start = await prepare();
  pending.push(Response.json(added, { status: 201 }), Response.json({ value: [added] }));
  assert.deepEqual(await start(), { status: "Unknown" });
  const repeat = await prepare();
  pending.push(Response.json({ ...added, id: existing.id }, { status: 201 }));
  assert.deepEqual(await repeat(), { status: "Unknown" });
});

for (const action of ["worksheet", "comment"]) {
  for (const code of [200, 307, 409, 423, 429, 503, "lost"] as const) {
    test(action + " sends exactly once on " + code, async t => {
      const state = action === "comment" ? await fixture(t) : await sheetFixture(t);
      const { pending, calls } = state;
      async function prepare() {
        if ("prepare" in state) return state.prepare();
        state.preflight();
        const step = state.plan();
        return step.prepare(await step.review(), "synthetic");
      }
      const start = await prepare();
      pending.push(code === "lost" ? new Error("connection lost") : code === 307 ?
        Response.redirect("https://example.invalid/other", code) :
        Response.json(action === "comment" ? receipt : added, { status: code }));
      assert.deepEqual(await start(), code === 409 ? { status: "Rejected", conflict: true } :
        { status: code === 429 ? "Rejected" : "Unknown" });
      await assert.rejects(start());
      assert.equal(calls.slice(7).filter(r => r.method === "POST").length, 1);
      assert.equal(calls.at(-1)?.method, "POST");
      assert.equal(calls.at(-1)?.redirect, "manual");
    });
  }
}

test("a nested workbook with a bare site GUID must match its sealed folder and exact filename", async t => {
  const nested = { ...book, parentReference: { driveId: drive, id: "01FOLDER", name: "Finance", siteId: tid,
    path: "/drives/" + drive + "/root:/Finance" } };
  const { plan, preflight, pending, calls } = await fixture(t, nested, change, true);
  preflight();
  const review = await plan().review();
  assert.deepEqual(review.fields.filter(f => f.label === "Folder" || f.label === "Workbook"),
    [{ label: "Folder", value: "/Finance" }, { label: "Workbook", value: "Budget.xlsx" }]);
  for (const change of [{ name: "budget.xlsx" }, { shared: {} },
    { parentReference: { ...nested.parentReference, id: "01OTHER" } },
    { parentReference: { ...nested.parentReference, siteId: oid } },
    { parentReference: { ...nested.parentReference, path: "/drives/" + drive + "/root:/Other" } }]) {
    pending.push(Response.json({ ...nested, ...change }));
    await assert.rejects(plan().review());
  }
  assert(calls.slice(8).every(r => r.method === "GET"));
});

test("shared items cannot issue a file stamp for Excel writes", async t => {
  const listed = { ...book, shared: { scope: "users" } };
  const { plan, calls } = await fixture(t, listed);
  await assert.rejects(plan().review());
  assert.equal(calls.length, 7);
});

test("another owner's business drive cannot issue an Excel target", async t => {
  await assert.rejects(fixture(t, book, change, false, tid), { code: "provider_error" });
});

test("both metadata checks require the signed-in creator and last editor", async t => {
  const { plan, pending, calls } = await fixture(t);
  for (const field of ["createdBy", "lastModifiedBy"]) {
    for (const actor of [undefined, { user: { id: tid } }, { application: { id: oid } }]) {
      for (const before of [true, false]) {
        if (!before) pending.push(Response.json(book), Response.json(sheet), Response.json(cell));
        pending.push(Response.json({ ...book, [field]: actor }));
        await assert.rejects(plan().review());
        assert.equal(pending.length, 0);
      }
    }
  }
  const requests = calls.slice(7);
  assert(requests.every(r => r.method === "GET"));
  for (const req of requests.filter(r => new URL(r.url).pathname.endsWith("/01BOOK"))) {
    const keys = new URL(req.url).searchParams.get("$select")?.split(",");
    assert(keys?.includes("createdBy") && keys.includes("lastModifiedBy"));
  }
});

for (const action of changes) {
  test(action.right.id + " independently verifies an exact root lookup without directory listing", async t => {
    const row = { ...book, parentReference: { ...book.parentReference, path: "/drives/" + drive + "/root:" } };
    const { input, reader, grant, pending, calls } = await fixture(t, row, action, false, oid, true);
    assert(!grant.rights.some(right => right.id === rootChildren.right.id));
    const comment = action === change;
    assert.deepEqual(action.right.requiresAny, [
      [listDrives.right.id], [rootChildren.right.id, itemChildren.right.id, rootByName.right.id],
      ...(comment ? [[listWorksheets.right.id]] : []),
    ]);
    const args = comment ? input : { driveId: input.driveId, driveItemId: input.driveItemId, name: added.name };
    const plan = () => action.plan(grant, args, reader);
    const offset = calls.length;
    const inspect = (last = row) =>
      pending.push(...[row, ...(comment ? [sheet, cell] : [sheets]), last].map(item => Response.json(item)));
    for (const drift of [book, { ...row, name: "Changed.xlsx" }, { ...row, cTag: '"other"' }]) {
      inspect(drift);
      await assert.rejects(plan().review());
      assert.equal(pending.length, 0);
    }
    const rights = grant.rights;
    for (const producer of [driveRootGet, rootByName]) {
      const step = plan();
      inspect();
      const approve = await step.review();
      grant.rights = rights.filter(r => r.id !== producer.right.id);
      assert.throws(() => step.prepare(approve, "synthetic"));
      grant.rights = rights;
    }
    const revoked = plan();
    inspect();
    const send = revoked.prepare(await revoked.review(), "synthetic");
    grant.rights = rights.filter(r => r.id !== rootByName.right.id);
    await assert.rejects(send());
    grant.rights = rights;
    await assert.rejects(send());
    assert(calls.slice(offset).every(r => r.method === "GET"));
    const step = plan();
    inspect();
    const review = await step.review();
    assert.deepEqual(review.fields.slice(0, 2).map(f => f.value), ["/", row.name]);
    pending.push(Response.json(comment ? receipt : added, { status: 201 }),
      Response.json(comment ? sheet : { value: [existing, added] }));
    assert.deepEqual(await step.prepare(review, "synthetic")(), { status: "Completed" });
    const posts = calls.slice(offset).filter(r => r.method === "POST");
    assert.equal(posts.length, 1);
    assert.equal(new URL(posts[0]!.url).pathname, "/" + action.transport.version +
      "/me/drive/items/01BOOK/workbook/" + (comment ? "comments" : "worksheets/add"));
    assert.deepEqual(await posts[0]!.json(), comment ? payload : { name: added.name });
  });
}
