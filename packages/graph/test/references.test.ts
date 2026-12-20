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

function fixture(t: TestContext, contracts: readonly ReadContract[] = [lists, rows, detail, global],
  respond?: (url: URL) => Response) {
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
    if (respond) return respond(new URL(request.url));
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

test("a site-scoped term set verifies both its sealed group and the provider parent before issuing a child handle", async t => {
  const group = "11111111-2222-3333-4444-555555555555";
  const other = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee";
  const id = "99999999-8888-7777-6666-555555555555";
  const site = "example.sharepoint.com," + group + "," + other;
  const root = "/sites/{site-id}/termStore";
  const sites = defineRead({ ...spec, op: "sharepoint.sites.followed", path: "/me/followedSites",
    fields: { id: "siteId" }, produces: { field: "id", kind: "sharepoint.site" } });
  const siteId = { kind: "sharepoint.site", from: [sites.operation.op] };
  const base = {
    ...spec, target: "sites", scope: "TermStore.Read.All", fields: { id: "guid" },
    args: { siteId: "siteId" }, ids: { "site-id": "siteId" }, consumes: { siteId }, example: { siteId: site },
  } as const;
  const groupOp = "sharepoint.taxonomy.groups";
  const setOp = "sharepoint.taxonomy.sets";
  const groups = defineRead({ ...base, op: groupOp, path: root + "/groups", produces: { field: "id", kind: groupOp } });
  const groupId = { kind: groupOp, from: [groupOp], parents: ["siteId"] };
  const grouped = {
    ...base, op: setOp, path: root + "/groups/{group-id}/sets", produces: { field: "id", kind: setOp },
    args: { ...base.args, groupId: "guid" }, ids: { ...base.ids, "group-id": "groupId" },
    consumes: { siteId, groupId }, example: { ...base.example, groupId: group },
  } as const;
  const sets = defineRead(grouped);
  const setId = { kind: setOp, from: [setOp], parents: ["siteId", "groupId"] };
  const set = {
    ...base, op: "sharepoint.taxonomy.set", path: root + "/sets/{set-id}", paging: "single",
    operationId: "sites.termStore.GetSets", documentation: "termstore-set-get", termSet: true,
    args: { ...grouped.args, setId: "guid" }, ids: { ...base.ids, "set-id": "setId" },
    example: { ...grouped.example, setId: id }, consumes: { siteId, groupId, setId },
    matchArgs: { "parentGroup.id": "groupId" }, produces: { field: "id", kind: "sharepoint.taxonomy.set" },
  } as const;
  const item = defineRead(set);
  for (const change of [{ termSet: undefined }, { scope: "Sites.Read.All" }, { matchArgs: undefined },
    { path: set.path + "/children" }, { fields: { id: "guid", parentGroup: { id: "guid" } } },
    { consumes: { ...set.consumes, setId: { ...setId, parents: ["siteId"] } } }] as const) {
    assert.throws(() => defineRead({ ...set, ...change }));
  }
  assert.deepEqual(item.references?.parents, ["siteId"]);
  const child = defineRead({ ...base, op: "fixture.terms", path: set.path + "/children", produces: { field: "id", kind: "fixture.term" },
    args: { ...base.args, setId: "guid" }, ids: set.ids, example: { ...base.example, setId: id },
    consumes: { siteId, setId: { kind: set.op, from: [set.op], parents: ["siteId"] } } });
  let parent: string | undefined;
  const { reader, grant, count } = fixture(t, [sites, groups, sets, item, child], url => {
    if (url.pathname.endsWith("/followedSites")) return Response.json({ value: [{ id: site }] });
    if (url.pathname.endsWith("/groups")) return Response.json({ value: [{ id: group }, { id: other }] });
    if (url.pathname.endsWith("/sets")) return Response.json({ value: [{ id }] });
    if (url.pathname.endsWith("/children")) return Response.json({ value: [] });
    assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "id", $expand: "parentGroup" });
    return Response.json({ id, parentGroup: { id: parent, name: "secret" } });
  });
  const selected = (await reader.read(grant, sites.operation.op, {})).items[0]?.id;
  const [a, b] = (await reader.read(grant, groupOp, { siteId: selected })).items;
  const args = { siteId: selected, groupId: a?.id };
  const input = { ...args, setId: (await reader.read(grant, setOp, args)).items[0]?.id };
  for (const wrong of [b?.id, group, undefined]) {
    await assert.rejects(reader.read(grant, set.op, { ...input, groupId: wrong }), { code: "invalid_arguments" });
  }
  assert.equal(count(), 3);
  for (parent of [undefined, other]) await assert.rejects(reader.read(grant, set.op, input), { code: "provider_error" });
  parent = group;
  const page = await reader.read(grant, set.op, input);
  assert.doesNotMatch(JSON.stringify(page), /secret|parentGroup|11111111|99999999/);
  const scoped = { siteId: selected, setId: page.items[0]?.id };
  await reader.read(grant, child.operation.op, scoped);
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== groupOp) },
    child.operation.op, scoped), { code: "unavailable" });
  assert.equal(count(), 7);
});

test("folder attachment metadata requires the same message and folder on both sides of every page", async t => {
  const folder = defineRead({ ...spec, op: "mail.folders.get", produces: { field: "id", kind: "mail.folder" } });
  const folderId = { kind: "mail.folder", from: [folder.operation.op] };
  const messages = defineRead({ ...spec, op: "mail.folders.messages", path: "/me/mailFolders/{mailFolder-id}/messages",
    consumes: { folderId }, args: { folderId: "id" }, ids: { "mailFolder-id": "folderId" }, example: { folderId: "F" },
    produces: { field: "id", kind: "mail.folderMessage" } });
  const messageId = { kind: "mail.folderMessage", from: [messages.operation.op], parents: ["folderId"] };
  const pin = {
    ...spec, op: "mail.attachments.inFolder", scope: "Mail.Read", mailAttachmentParent: true,
    path: "/me/mailFolders/{mailFolder-id}/messages/{message-id}/attachments",
    operationId: "me.mailFolders.messages.ListAttachments", documentation: "message-list-attachments",
    consumes: { folderId, messageId }, produces: { field: "id", kind: "mail.attachment" },
    ids: { "mailFolder-id": "folderId", "message-id": "messageId" }, args: { folderId: "id", messageId: "id" },
    fields: { id: "id", name: { nullable: "string" }, contentType: { nullable: "string" }, size: "number", isInline: "boolean" },
    example: { folderId: "F", messageId: "M" },
  } as const;
  const attachments = defineRead(pin);
  for (const change of [{ consumes: { folderId, messageId: { ...messageId, parents: [] } } },
    { fields: { ...pin.fields, contentBytes: "string" } }, { scope: "Mail.ReadBasic" }, { skipSelect: true }] as const) {
    assert.throws(() => defineRead({ ...pin, ...change }));
  }
  const message = { id: "M=", parentFolderId: "F=" };
  const probes: object[] = [];
  const { reader, grant, saved, urls } = fixture(t, [folder, messages, attachments], url => {
    if (url.pathname.endsWith("/lists")) return Response.json({ value: [{ id: "F=", name: "folder" }] });
    if (url.pathname.endsWith("/messages")) return Response.json({ value: [{ id: "M=", name: "message" }] });
    if (url.pathname.endsWith("/attachments")) {
      const value = [{ id: "attachment", name: "file", contentType: null, size: 5, isInline: false, contentBytes: "hidden" }];
      return Response.json(url.searchParams.has("$skip") ? { value } : { value, "@odata.nextLink": url.href + "&$skip=1" });
    }
    assert.equal(url.href, "https://graph.microsoft.com/v1.0/me/mailFolders/F%3D/messages/M%3D?%24select=id%2CparentFolderId");
    return Response.json(probes.shift() ?? message);
  });
  const selected = (await reader.read(grant, folder.operation.op, {})).items[0]?.id;
  const id = (await reader.read(grant, messages.operation.op, { folderId: selected })).items[0]?.id;
  const args = { folderId: selected, messageId: id };
  const first = await reader.read(grant, pin.op, args);
  assert.ok(first.cursor);
  assert.doesNotMatch(JSON.stringify(first), /hidden|attachment/);
  assert.equal(urls.length, 5);
  const count = saved.size;
  probes.push({ ...message, id: "other" });
  await assert.rejects(reader.read(grant, pin.op, args, first.cursor), { code: "provider_error" });
  assert.equal(urls.length, 6);
  probes.push(message, { ...message, parentFolderId: "moved" });
  await assert.rejects(reader.read(grant, pin.op, args, first.cursor), { code: "provider_error" });
  assert.equal(urls.length, 9);
  assert.equal(saved.size, count);
  assert.equal((await reader.read(grant, pin.op, args, first.cursor)).complete, true);
  assert.equal(urls.length, 12);
});

test("drive search encodes one bounded literal, binds paging to it and excludes other drives", async t => {
  const own = defineRead({ ...spec, op: "files.drives.list", ownDrive: true, path: "/me/drives",
    fields: { id: "driveId" }, produces: { field: "id", kind: "files.drive" } });
  const pinned = {
    ...spec, op: "files.drive.root.search", target: "drives", driveSearch: true, version: "v1.0",
    path: "/drives/{drive-id}/root/search(q='{q}')", documentation: "driveitem-search", scope: "Files.Read",
    operationId: "v1.0:api/driveitem-search.md#GET /drives/{}/root/search(q='{}')", pagingKey: "$skipToken",
    args: { driveId: "driveId", q: "text" }, ids: { "drive-id": "driveId" }, example: { driveId: "b!drive", q: "Tax" },
    consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] } }, produces: undefined, localItem: true,
    matchArgs: { "parentReference.driveId": "driveId" }, fields: { name: "string", size: "number",
      file: { nullable: { mimeType: "string" } }, folder: { nullable: { childCount: "number" } } },
  } as const;
  const search = defineRead(pinned);
  for (const change of [{ driveSearch: undefined }, { version: "beta" }, { path: pinned.path.replace("/root", "") },
    { scope: "Files.Read.All" }, { fields: { ...pinned.fields, content: "string" } }, { localItem: undefined },
    { consumes: undefined }, { skipSelect: true }, { pagingKey: "$skiptoken" } ] as const) {
    assert.throws(() => defineRead({ ...pinned, ...change }));
  }
  const fields = { name: "name", size: 5, file: { mimeType: "text/plain" }, folder: null };
  const parentReference = { id: "folder", driveId: "b!drive" };
  let drift = false;
  let patch = {};
  const { reader, grant, urls } = fixture(t, [own, search], url => {
    if (url.pathname.endsWith("/drives")) return Response.json({ value: [
      { id: "b!drive", owner: { user: { id: "subject" } }, driveType: "business" },
    ] });
    return Response.json({ value: [{ ...fields, id: "hidden", parentReference, content: "hidden", ...patch }],
      "@odata.nextLink": url.searchParams.has("$skipToken") ? undefined :
        (drift ? url.href.replace("Alice", "Bob") : url.href) + "&$skipToken=abc" });
  });
  const driveId = (await reader.read(grant, own.operation.op, {})).items[0]?.id;
  const input = { driveId, q: "Alice's café 3" };
  for (const q of ["", " ", "..", "a/b", "%27", "a#b", "a+b", "x')", "a\u0000", "ｘ", "a".repeat(257)]) {
    await assert.rejects(reader.read(grant, pinned.op, { driveId, q }), { code: "invalid_arguments" });
  }
  await assert.rejects(reader.read(grant, pinned.op, pinned.example), { code: "invalid_arguments" });
  assert.equal(urls.length, 1);
  const page = await reader.read(grant, pinned.op, input);
  assert.deepEqual(page.items, [fields]);
  assert.equal(new URL(urls[1] ?? "").pathname, "/v1.0/drives/b!drive/root/search(q='Alice%27%27s%20caf%C3%A9%203')");
  await assert.rejects(reader.read(grant, pinned.op, { driveId, q: "Bob" }, page.cursor), { code: "invalid_cursor" });
  assert.equal((await reader.read(grant, pinned.op, input, page.cursor)).complete, true);
  for (patch of [{ remoteItem: {} }, { parentReference: { ...parentReference, driveId: "b!other" } },
    { parentReference: { driveId: parentReference.driveId } }, { file: null }, { folder: { childCount: 1 } }]) {
    await assert.rejects(reader.read(grant, pinned.op, input), { code: "provider_error" });
  }
  patch = {};
  drift = true;
  await assert.rejects(reader.read(grant, pinned.op, input), { code: "provider_error" });
});

test("business roots require the selected own drive before I/O and a current local realm before sealing", async t => {
  const { rootChecks, rootEvidence } = await import("../src/file-evidence.ts");
  const own = defineRead({ ...spec, op: "files.drives.list", ownDrive: true, path: "/me/drives",
    fields: { id: "driveId" }, produces: { field: "id", kind: "files.drive" } });
  const driveId = { kind: "files.drive", from: ["files.drives.list"] };
  const pinned = {
    ...spec, op: "files.drive.root.get", scope: "Files.Read", path: "/me/drive/root",
    operationId: "v1.0:api/driveitem-get.md#GET /me/drive/root", documentation: "driveitem-get", paging: "single",
    fields: { id: "driveItemId" }, produces: { field: "id", kind: "files.driveRoot" },
    rootEvidence: true, localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
    args: { driveId: "driveId" }, example: { driveId: "b!drive" }, consumes: { driveId },
  } as const;
  const root = defineRead(pinned);
  for (const change of [{ rootEvidence: undefined }, { localItem: undefined }, { matchArgs: undefined },
    { path: "/me/drive" }, { scope: "Files.ReadWrite" }, { produces: { field: "id", kind: "files.driveItem" } },
    { consumes: { driveId: { ...driveId, global: true } } }, { fields: { ...pinned.fields, name: "string" } }] as const) {
    assert.throws(() => defineRead({ ...pinned, ...change }));
  }
  const tid = "11111111-2222-3333-4444-555555555555";
  const ids = { tenantId: tid, siteId: tid, webId: tid, listId: "22222222-2222-3333-4444-555555555555" };
  const row = { id: "root", root: {}, folder: {}, parentReference: { driveId: "b!drive" }, sharepointIds: ids };
  let change = {};
  const { reader, grant, saved, urls } = fixture(t, [own, root], url => {
    if (url.pathname === "/v1.0/me/drives") return Response.json({ value: ["personal", "drive", "other"].map(name =>
      ({ id: "b!" + name, driveType: name === "personal" ? "personal" : "business", owner: { user: { id: "subject" } } })) });
    assert.equal(url.pathname, "/v1.0/me/drive/root");
    assert.deepEqual(Object.fromEntries(url.searchParams), { $select: rootChecks.join(",") });
    return Response.json({ ...row, ...change });
  });
  grant.identity.tid = tid;
  const [personal, drive, other] = (await reader.read(grant, own.operation.op, {})).items;
  await assert.rejects(reader.read(grant, pinned.op, pinned.example), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, pinned.op, { driveId: personal?.id }), { code: "unavailable" });
  assert.equal(urls.length, 1);
  for (change of [{ shared: {} }, { root: null }, { parentReference: { driveId: "b!other" } },
    { sharepointIds: { ...ids, tenantId: ids.listId } }]) {
    await assert.rejects(reader.read(grant, pinned.op, { driveId: drive?.id }), { code: "provider_error" });
  }
  assert.equal(saved.size, 1);
  change = {};
  const page = await reader.read(grant, pinned.op, { driveId: drive?.id });
  const input = { driveId: drive?.id, parentId: page.items[0]?.id };
  const consumes = { driveId, parentId: { kind: "files.driveRoot", from: [pinned.op], parents: ["driveId"] } };
  assert.match(String(input.parentId), referencePattern);
  assert.doesNotMatch([...saved.values()].join(), /sharepointIds|22222222-2222/);
  const proof = await reader.resolveChange(grant, consumes, input);
  assert.equal(proof.roots.get("parentId"), rootEvidence(row, tid, "b!drive"));
  assert.ok(proof.roots.has("parentId"));
  assert.equal(proof.expiresAt, pageExpiry(page));
  await assert.rejects(reader.resolveChange(grant, consumes, { ...input, driveId: other?.id }), { code: "invalid_arguments" });
  grant.rights = [root.right];
  assert.throws(() => proof.recheck(), { code: "unavailable" });
});
