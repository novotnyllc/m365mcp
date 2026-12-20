import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { sharingSpecs } from "../../src/file-sharing.ts";
import { itemChildren, listDrives, rootChildren } from "../../src/reads/files.ts";
import { sharingReads } from "../../src/reads/file-sharing.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const identity = { tid: crypto.randomUUID(), oid: crypto.randomUUID() };
const drive = { id: "b!private", name: "Work", driveType: "business", owner: { user: { id: identity.oid } } };
const parent = { id: "root", driveId: drive.id, path: "/drives/" + drive.id + "/root:", siteId: crypto.randomUUID() };
const item = { id: "Selected", name: "Private", size: 321, eTag: "PrivateVersion",
  parentReference: parent, shared: { owner: drive.owner, sharedBy: "PRIVATE" },
  sharepointIds: { tenantId: identity.tid, siteId: parent.siteId, webId: crypto.randomUUID(), listId: crypto.randomUUID() } };
const status = "files.sharing.status", roles = "files.sharing.roles";
const reads = [listDrives, rootChildren, itemChildren, ...sharingReads];
const endpoint = "https://graph.microsoft.com/beta/drives/b!private/items/Selected/permissions?%24select=roles";
const metadata = "https://graph.microsoft.com/v1.0/drives/b!private/items/Selected?%24select=" +
  "id%2Cshared%2CparentReference%2CremoteItem%2CsharepointIds%2CeTag%2Cdeleted%2Cmalware%2CpendingOperations";

function ref(page: Page) {
  const id = page.items[0]?.id;
  assert(typeof id === "string" && id.startsWith("ref_"));
  return id;
}

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, data, _expires, check) {
      check();
      assert.doesNotMatch(data, /PRIVATE|PrivateVersion|recipient|webUrl/);
      const key = crypto.randomUUID();
      saved.set(key, data);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const trace: string[] = [], requests: string[] = [], replies: object[] = [];
  const grant: GraphGrant = {
    identity, clientId: "app", lineage: "first", generation: 1, revision: 1, rev: "current", policyVersion: "v1",
    rights: reads.map(r => r.right), recheck() {}, dispatch(op, prepare) { trace.push(op); return prepare("synthetic")(); },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    assert.equal(request.method, "GET");
    assert.equal(request.redirect, "manual");
    requests.push(request.url);
    const row = replies.shift();
    assert.ok(row);
    return Response.json(row);
  });
  async function list(row: object = item, source = drive) {
    replies.push({ value: [source] }, { value: [row] });
    const driveId = ref(await reader.read(grant, "files.drives.list", {}));
    const driveItemId = ref(await reader.read(grant, "files.drive.root.children.list", { driveId }));
    return { driveId, driveItemId };
  }
  async function select() {
    const args = await list();
    replies.push(item);
    const page = await reader.read(grant, status, args);
    const driveItemId = ref(page);
    assert.deepEqual(page.items, [{ id: driveItemId, sharedIndicator: true }]);
    return { ...args, driveItemId };
  }
  return { saved, reader, grant, trace, requests, replies, list, select };
}

test("individual sharing roles use the selected business item and recheck every page without returning other facets", async t => {
  const { reader, grant, trace, requests, replies, select } = fixture(t);
  const args = await select();
  const next = endpoint + "&%24skiptoken=opaque";
  replies.push(item, { value: [{ roles: ["read"], id: "PRIVATE", link: { webUrl: "PRIVATE" },
    invitation: { email: "PRIVATE" }, shareId: "PRIVATE", grantedToV2: { user: "PRIVATE" } }], "@odata.nextLink": next }, item);
  const page = await reader.read(grant, roles, args);
  assert(page.cursor);
  assert.deepEqual(page, { items: [{ roles: ["read"] }], complete: false, cursor: page.cursor });
  replies.push(item, { value: [{ roles: ["owner", "write"] }] }, item);
  assert.deepEqual(await reader.read(grant, roles, args, page.cursor), { items: [{ roles: ["owner", "write"] }], complete: true });
  assert.deepEqual(trace.slice(2), [status, status, roles, status, status, roles, status]);
  assert.deepEqual(requests.slice(2), [metadata, metadata, endpoint, metadata, metadata, next, metadata]);
});

test("nested status binds the immediate parent and reports marker absence only", async t => {
  const { reader, grant, replies, list } = fixture(t);
  const parentRef = await list();
  const nested = { ...item, id: "Child", shared: null,
    parentReference: { ...parent, id: item.id, path: parent.path + "/Private" } };
  replies.push({ value: [nested] }, nested);
  const driveItemId = ref(await reader.read(grant, "files.drive.item.children.list", parentRef));
  const page = await reader.read(grant, status, { ...parentRef, driveItemId });
  assert.deepEqual(page.items, [{ id: ref(page), sharedIndicator: false }]);
});

test("roles reject raw, unverified, cross-grant, personal and unselected references before dispatch", async t => {
  const { reader, grant, list, select, requests } = fixture(t);
  const args = await select();
  const listed = await list();
  const personal = await list(item, { ...drive, driveType: "personal" });
  const unknown = await list({ ...item, sharepointIds: null });
  const before = requests.length;
  for (const bad of [listed, { ...args, driveItemId: item.id }, { ...args, driveId: drive.id },
    { ...args, token: "PRIVATE" }, { ...args, limit: 5 }]) await assert.rejects(reader.read(grant, roles, bad));
  for (const bad of [personal, unknown]) await assert.rejects(reader.read(grant, status, bad));
  for (const op of [status, roles, "files.drives.list", "files.drive.root.children.list"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== op) }, roles, args));
  }
  await assert.rejects(reader.read({ ...grant, lineage: "other" }, roles, args));
  assert.equal(requests.length, before);
});

test("role reads stop on identity drift, bad versions, denied facets or unbounded pages", async t => {
  const { reader, grant, select, requests, replies, saved } = fixture(t);
  const args = await select();
  const size = saved.size;
  for (const change of [{ id: "other" }, { eTag: "changed" }, { remoteItem: {} }, { deleted: {} },
    { shared: { owner: { user: { id: crypto.randomUUID() } } } }, { shared: null },
    { sharepointIds: { ...item.sharepointIds, tenantId: crypto.randomUUID() } },
    { parentReference: { ...parent, id: "other" } }, { parentReference: { ...parent, path: parent.path + "/Moved" } }]) {
    const before = requests.length;
    replies.push({ ...item, ...change });
    await assert.rejects(reader.read(grant, roles, args), { code: "unavailable" });
    assert.equal(requests.length, before + 1);
  }
  const valid = { roles: ["write"] };
  replies.push(item, { value: [valid] }, { ...item, eTag: "changed" });
  await assert.rejects(reader.read(grant, roles, args), { code: "unavailable" });
  for (const response of [{ value: [{ roles: ["PRIVATE"] }] }, { value: [{ roles: [] }] }, { value: [valid, {}] },
    { value: Array(11).fill(valid) }, { value: [valid], "@odata.nextLink": endpoint + "&$expand=link&$skip=2" }]) {
    replies.push(item, response, item);
    await assert.rejects(reader.read(grant, roles, args));
  }
  assert.equal(saved.size, size);
  assert.equal(replies.length, 0);
});

test("sharing contracts admit no direct permission shortcut, secret fields, alternate issuer or extra scope", () => {
  for (const [i, spec] of sharingSpecs().entries()) {
    const base = { ...spec, label: sharingReads[0].operation.label, description: "Example", terms: "sharing",
      example: { driveId: drive.id, driveItemId: item.id } };
    assert.equal(defineRead(base).right.id, sharingReads[i]?.right.id);
    for (const patch of [{ scope: "Files.Read.All" }, { skipSelect: true as const }, { consumes: {} },
      { fields: { ...spec.fields, link: "string" as const } }, { ids: {} }, { path: spec.path + "/invite" }]) {
      assert.throws(() => defineRead({ ...base, ...patch }));
    }
  }
});
