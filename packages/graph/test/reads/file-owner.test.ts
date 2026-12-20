import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { selectorReads, metricReads } from "../../src/reads/file-selectors.ts";
import { defineRead } from "../../src/contracts.ts";
import { metricSpecs, ownerSpecs } from "../../src/file-owner.ts";
import { ownerReads } from "../../src/reads/file-owner.ts";
import { driveRootGet, itemChildren, itemVersions, listDrives, rootChildren } from "../../src/reads/files.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const identity = { tid: crypto.randomUUID(), oid: crypto.randomUUID() };
const drive = { id: "b!drive", name: "Work", driveType: "business", owner: { user: { id: identity.oid } } };
const realm = { tenantId: identity.tid, siteId: crypto.randomUUID(), webId: crypto.randomUUID(), listId: crypto.randomUUID() };
const parent = { driveId: drive.id, siteId: realm.siteId, path: "/drives/" + drive.id + "/root:", id: "root" };
const file = { id: "Selected", name: "Plan.txt", size: 4, eTag: "privateVersion", cTag: "privateContent",
  file: { mimeType: "text/plain" }, parentReference: parent, sharepointIds: realm };
const folder = { ...file, id: "Folder", name: "Reports", file: undefined, folder: {} };
const version = { id: "2.0", size: 35, lastModifiedDateTime: "2026-01-31T18:04:05Z", lastModifiedBy: "privateEditor" };
const reads = [...metricReads, ...selectorReads.filter(r => r.transport.target === "me" || r.transport.target === "users"), driveRootGet, listDrives, rootChildren, itemChildren, itemVersions, ...ownerReads];
const graph = "https://graph.microsoft.com";
const anonymous = "https://a1.files.1drv.com/opaque";
const redirect = (location: string) => new Response(null, { status: 302, headers: { location } });
const bytes = () => new Response("ab", { status: 206, headers: {
  "Content-Range": "bytes 1-2/4", "Content-Length": "2", "Content-Type": "text/plain",
} });

function ref(page: Page, index = 0) {
  const id = page.items[index]?.id;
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
      assert.doesNotMatch(data, /private|files\.1drv\.com/);
      const key = crypto.randomUUID();
      saved.set(key, data);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const requests: Request[] = [], replies: object[] = [], trace: string[] = [];
  const grant: GraphGrant = {
    identity, clientId: "app", lineage: "first", generation: 1, revision: 1, rev: "r", policyVersion: "v1",
    rights: reads.map(r => r.right), recheck() {}, dispatch(op, prepare) { trace.push(op); return prepare("synthetic")(); },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    requests.push(request);
    assert.equal(request.method, "GET");
    assert.equal(request.redirect, "manual");
    assert.equal(request.headers.has("authorization"), request.url !== anonymous);
    const row = replies.shift();
    assert(row);
    return row instanceof Response ? row : Response.json(row);
  });
  const read = (op: string, input: unknown, cursor?: string) => reader.read(grant, op, input, cursor);
  async function select(row: object = file, owner = drive) {
    replies.push({ value: [owner] }, { value: [row] });
    const driveId = ref(await read(listDrives.right.id, {}));
    const driveItemId = ref(await read(rootChildren.right.id, { driveId }));
    return { driveId, driveItemId };
  }
  return { requests, replies, trace, grant, reader, select, read, saved };
}

test("owner selectors never fetch a bare default drive or substitute a supplied user id", async t => {
  const f = fixture(t);
  const { driveId } = await f.select();
  const root = { id: "root", folder: {}, root: {}, name: "Work", size: 2, sharepointIds: realm, parentReference: { driveId: drive.id } };
  f.replies.push({ value: [drive] }, drive, root);
  assert.deepEqual((await f.read("files.owner.users.list", {})).items, [{ name: "Work", driveType: "business" }]);
  const current = await f.read("files.owner.drives.metadata", { driveId });
  assert.deepEqual(current.items, [{ id: driveId, name: "Work", driveType: "business" }]);
  assert.deepEqual((await f.read("files.owner.drives.root", { driveId })).items, [{ name: "Work", size: 2 }]);
  assert.deepEqual(f.requests.slice(-3).map(r => new URL(r.url).pathname),
    ["/beta/users/" + identity.oid + "/drives", "/beta/drives/b!drive", "/beta/drives/b!drive/root"]);
  const before = f.requests.length;
  await assert.rejects(f.read("files.owner.users.list", { userId: crypto.randomUUID() }));
  await assert.rejects(f.read("files.owner.drives.root", { driveId: drive.id }));
  assert.equal(f.requests.length, before);
  f.replies.push({ ...drive, owner: { user: { id: crypto.randomUUID() } } },
    { ...root, sharepointIds: { ...realm, tenantId: crypto.randomUUID() } });
  await assert.rejects(f.read("files.owner.drives.metadata", { driveId }));
  await assert.rejects(f.read("files.owner.drives.root", { driveId }));
});

for (const subject of ["me", "users"]) {
  const prefix = "files.owner." + subject + ".";
  const path = (subject === "me" ? "/me" : "/users/" + identity.oid) + "/drive/items/";
  test(subject + " binds both content requests to an unchanged owner text file and strips download credentials", async t => {
    const f = fixture(t);
    const args = await f.select();
    const range = { ...args, offset: 1, length: 2 };
    f.replies.push(file);
    assert.deepEqual((await f.read(prefix + "item", args)).items, [{ id: args.driveItemId, name: file.name, size: 4 }]);
    for (const method of ["textRange", "textDownload"]) {
      const redirecting = method === "textDownload";
      f.replies.push(file, ...(redirecting ? [redirect(anonymous)] : []), bytes(), file);
      const before = f.requests.length;
      const page = await f.read(prefix + method, range);
      assert.deepEqual(page, { complete: true, items: [{ mediaType: "text/plain", base64: "YWI=", offset: 1, total: 4 }] });
      const calls = f.requests.slice(before);
      assert(calls.every((_, i) => f.trace[before + i] === prefix + method));
      const check = "/v1.0" + path + file.id;
      assert.deepEqual(calls.map(r => new URL(r.url).pathname), [check, "/beta" + path + file.id +
        (redirecting ? "/content" : "/contentStream"), ...(redirecting ? ["/opaque"] : []), check]);
      assert.equal(calls.at(-2)?.headers.get("range"), "bytes=1-2");
      if (redirecting) {
        assert.equal(calls[1]?.headers.get("range"), null);
        assert.equal(calls[2]?.headers.get("authorization"), null);
      }
    }
    const moved = { ...file, parentReference: { ...parent, driveId: "b!other" } };
    f.replies.push(moved, file, bytes(), { ...file, eTag: "changed" }, file, redirect("https://wrong.invalid/path"),
      file, redirect(anonymous), redirect(anonymous));
    await assert.rejects(f.read(prefix + "textRange", range));
    await assert.rejects(f.read(prefix + "textRange", range));
    await assert.rejects(f.read(prefix + "textDownload", range));
    await assert.rejects(f.read(prefix + "textDownload", range));
    assert.equal(f.replies.length, 0);
    const before = f.requests.length;
    await assert.rejects(f.read(prefix + "textRange", { ...range, userId: identity.oid }));
    await assert.rejects(f.read(prefix + "textDownload", { ...range, length: 10 }));
    await assert.rejects(f.reader.read({ ...f.grant, rights: f.grant.rights.filter(r => r.id !== rootChildren.right.id) },
      prefix + "textRange", range));
    assert.equal(f.requests.length, before);
  });

  test(subject + " authenticates the selected folder before and after every page", async t => {
    const f = fixture(t);
    const args = await f.select(folder);
    const child = { ...file, parentReference: { ...parent, id: folder.id, path: parent.path + "/" + folder.name } };
    const url = graph + "/beta" + path + folder.id + "/children?%24select=name%2Csize%2CparentReference%2CremoteItem%2Cdeleted&%24top=5";
    const next = url + "&%24skipToken=token";
    f.replies.push(folder, { value: [child], "@odata.nextLink": next }, folder, folder, { value: [] }, folder);
    const op = prefix + "children";
    const page = await f.read(op, args);
    assert.equal(f.requests.at(-2)?.url, url);
    assert(!page.complete && page.cursor);
    assert.deepEqual(page.items, [{ name: file.name, size: file.size }]);
    assert.deepEqual(await f.read(op, args, page.cursor), { items: [], complete: true });
    assert.equal(f.requests.at(-2)?.url, next);
    const replacement = await f.select(folder);
    const count = f.requests.length;
    await assert.rejects(f.read(op, replacement, page.cursor), { code: "invalid_cursor" });
    assert.equal(f.requests.length, count);
    for (const row of [{ ...child, parentReference: parent }, { ...child, remoteItem: {} }]) {
      f.replies.push(folder, { value: [row] }, folder);
      await assert.rejects(f.read(op, args));
    }
    f.replies.push(folder, { value: [child] }, { ...folder, name: "Moved" });
    await assert.rejects(f.read(op, args));
    assert.equal(f.replies.length, 0);
  });
}

test("each version metadata selector binds its own issuer, parent item and grant, without content or editor disclosure", async t => {
  const f = fixture(t);
  const args = await f.select();
  let prior;
  for (const subject of ["me", "users", "drives"]) {
    const prefix = "files.owner." + subject + ".";
    const direct = subject === "drives";
    const source = direct ? itemVersions.right.id : prefix + "versions";
    const history = { value: [version] };
    f.replies.push(...(direct ? [history] : [file, history, file]), file, version, file);
    const versionId = ref(await f.read(source, args));
    const selected = { ...args, versionId };
    const op = prefix + "version";
    const detail = await f.read(op, selected);
    assert.deepEqual(detail.items, [{ id: versionId, size: version.size, lastModifiedDateTime: version.lastModifiedDateTime }]);
    assert(f.requests.at(-2)?.url.endsWith("/versions/2.0"));
    const before = f.requests.length;
    await assert.rejects(f.read(op, { ...args, versionId: "2.0" }));
    if (prior) await assert.rejects(f.read(op, { ...args, versionId: prior }));
    await assert.rejects(f.reader.read({ ...f.grant, lineage: "other" }, op, selected));
    assert.equal(f.requests.length, before);
    f.replies.push(file, { ...version, id: "3.0" }, file);
    await assert.rejects(f.read(op, selected));
    prior = versionId;
  }
});

test("every owner descriptor rejects a different issuer, projection, selector, version or scope", () => {
  for (const spec of [...ownerSpecs(), ...metricSpecs()]) {
    const base = { ...spec, label: ownerReads[0]!.operation.label, description: "Example", terms: "files",
      example: Object.fromEntries(Object.keys(spec.args ?? {}).map(k =>
        [k, ({ driveId: drive.id, rootId: "root", driveItemId: file.id, versionId: version.id, offset: 0, length: 1 } as Record<string, unknown>)[k]])) };
    assert.equal(defineRead(base).right.id, spec.op);
    const other = spec.version === "beta" ? { version: "v1.0" as const } : { version: "beta" as const };
    if (spec.path.includes("/analytics") || spec.path.endsWith("/activities")) {
      assert.throws(() => defineRead({ ...base, op: "files.activity", topic: "files.activity" }));
    }
    for (const patch of [{ path: spec.path + "/content" }, other, { consumes: {} },
      { fields: { ...spec.fields, webUrl: "string" as const } }, { scope: "Files.Read.All" }]) {
      assert.throws(() => defineRead({ ...base, ...patch }));
    }
  }
});

const rootRow = { id: "root", folder: {}, root: {}, name: "Work", size: 2, sharepointIds: realm,
  parentReference: { driveId: drive.id } };
const markerRow = { id: "Entry", name: "Plan.txt", parentReference: { driveId: drive.id }, webUrl: "privatePointer" };

for (const target of ["drives", "me", "users"]) {
  test(target + " drive changes bind the cursor to one root, account, series, version and expiry", async t => {
    const f = fixture(t);
    const direct = target === "drives";
    const { driveId } = await f.select();
    if (!direct) f.replies.push(rootRow);
    const args = { driveId, ...(!direct && { rootId: ref(await f.read("files.drive.root.get", { driveId })) }) };
    const op = "files.owner." + target + ".delta";
    const path = graph + "/beta/" + (direct ? "drives/b!drive" : target === "me" ? "me/drive" :
      "users/" + identity.oid + "/drive") + "/root/delta";
    const next = path + "(token='FirstPage')";
    const delta = path + "?token=NextSet";
    function page(data: object) {
      if (direct) f.replies.push(data);
      else f.replies.push(rootRow, data, rootRow);
    }
    page({ value: [markerRow], "@odata.nextLink": next });
    const first = await f.read(op, args);
    assert.equal(f.requests.at(direct ? -1 : -2)?.url,
      path + "?%24select=id%2Cname%2CparentReference%2CremoteItem%2Cdeleted%2Croot&%24top=5");
    assert(first.cursor && !first.complete && !first.deltaCursor);
    const marker = first.items[0]?.marker;
    assert(typeof marker === "string" && marker.startsWith("change_"));
    assert.deepEqual(first.items, [{ marker, name: "Plan.txt", removed: false }]);
    const before = f.requests.length;
    await assert.rejects(f.read(op, { ...args, limit: 6 }, first.cursor), { code: "invalid_cursor" });
    await assert.rejects(f.reader.read({ ...f.grant, lineage: "other" }, op, args, first.cursor));
    await assert.rejects(f.reader.read({ ...f.grant, rights: f.grant.rights.filter(r =>
      r.id !== (direct ? "files.drives.list" : "files.drive.root.get")) }, op, args, first.cursor));
    assert.equal(f.requests.length, before);
    page({ value: [], "@odata.deltaLink": delta });
    const complete = await f.read(op, args, first.cursor);
    assert(complete.complete && !complete.cursor && complete.deltaCursor);
    assert.equal(f.requests.at(direct ? -1 : -2)?.url, next);
    page({ value: [{ id: markerRow.id, deleted: {}, name: "privateName" }], "@odata.deltaLink": path + "?(token='Following')" });
    const changes = await f.read(op, args, complete.deltaCursor);
    assert.equal(f.requests.at(direct ? -1 : -2)?.url, delta);
    assert.deepEqual(changes.items, [{ marker, removed: true, name: null }]);
    assert(changes.deltaCursor);
    const original = JSON.parse(f.saved.get(first.cursor)!);
    const final = JSON.parse(f.saved.get(changes.deltaCursor)!);
    assert.equal(final.expiresAt, original.expiresAt);
    assert.equal(final.series, original.series);
    assert.doesNotMatch(JSON.stringify([first, complete, changes]), /Entry|private|FirstPage|NextSet|graph\.microsoft/);
    page({ value: [markerRow], "@odata.deltaLink": delta });
    assert.notEqual((await f.read(op, args)).items[0]?.marker, marker);
    const count = f.requests.length;
    f.saved.set(changes.deltaCursor, JSON.stringify({ ...final, delta: delta + "&extra=x" }));
    await assert.rejects(f.read(op, args, changes.deltaCursor), { code: "invalid_cursor" });
    f.saved.set(changes.deltaCursor, JSON.stringify({ ...final, expiresAt: Date.now() - 1 }));
    await assert.rejects(f.read(op, args, changes.deltaCursor), { code: "invalid_cursor" });
    assert.equal(f.requests.length, count);
    if (!direct) {
      const other = { ...rootRow, sharepointIds: { ...realm, listId: crypto.randomUUID() } };
      f.replies.push(other, rootRow, { value: [markerRow], "@odata.deltaLink": delta }, other);
      await assert.rejects(f.read(op, args));
      await assert.rejects(f.read(op, args));
      assert.equal(f.replies.length, 0);
    }
  });
}

test("drive feeds reject ambiguous envelopes, external selectors and malformed change records", async t => {
  const f = fixture(t);
  const { driveId } = await f.select();
  const op = "files.owner.drives.delta";
  const path = graph + "/beta/drives/b!drive/root/delta";
  const delta = path + "?token=NextSet";
  for (const link of [delta + "&extra=x", delta.replace("beta", "v1.0"), delta.replace("/root", ""),
    delta.replace("b!drive", "b!other"), delta.replace("graph.microsoft.com", "example.invalid"),
    path + "?token=latest", path + "(token='../other')", path + "?token=x#z"]) {
    f.replies.push({ value: [], "@odata.nextLink": link });
    await assert.rejects(f.read(op, { driveId }), { code: "provider_error" });
  }
  for (const response of [{ value: [] }, { value: [], "@odata.nextLink": delta, "@odata.deltaLink": delta },
    ...[{ remoteItem: {} }, { parentReference: { driveId: "b!other" } }, { deleted: true }, { id: "a/b" },
      { "@removed": {} }, { name: "https://invalid.example" }].map(patch =>
      ({ value: [{ ...markerRow, ...patch }], "@odata.deltaLink": delta }))]) {
    f.replies.push(response);
    await assert.rejects(f.read(op, { driveId }));
  }
  assert.equal(f.replies.length, 0);
});

test("explicit delta uses only the selected business drive and its own read grant, including on resume", async t => {
  const f = fixture(t);
  const op = "files.owner.drives.delta";
  const another = { ...drive, id: "b!other" };
  f.replies.push({ value: [drive, another, { ...drive, id: "b!personal", driveType: "personal" }] });
  const drives = await f.read("files.drives.list", {});
  const rights = f.grant.rights.filter(r => r.id === op || r.id === "files.drives.list");
  const grant = { ...f.grant, rights };
  const driveId = ref(drives);
  const read = (id: string, cursor?: string) => f.reader.read(grant, op, { driveId: id }, cursor);
  await assert.rejects(read(drive.id));
  await assert.rejects(read(ref(drives, 2)));
  await assert.rejects(f.reader.read({ ...grant, rights: rights.filter(r => r.id !== op) }, op, { driveId }));
  await assert.rejects(f.reader.read(grant, "files.owner.me.delta", { driveId }));
  await assert.rejects(f.reader.read(grant, "files.owner.users.delta", { driveId }));
  assert.deepEqual(f.trace, ["files.drives.list"]);
  const path = graph + "/beta/drives/b!drive/root/delta";
  // Both pinned driveitem-delta examples omit parentReference on live rows.
  const next = path + "?token=FirstPage";
  f.replies.push({ value: [{ id: "file", name: "Report" }], "@odata.nextLink": next });
  const page = await read(driveId);
  assert.ok(page.cursor);
  assert.equal(page.items[0]?.name, "Report");
  await assert.rejects(read(ref(drives, 1), page.cursor), { code: "invalid_cursor" });
  f.replies.push({ value: [drive] });
  const relisted = await f.read("files.drives.list", {});
  await assert.rejects(read(ref(relisted), page.cursor), { code: "invalid_cursor" });
  assert.deepEqual(f.trace, ["files.drives.list", op, "files.drives.list"]);
  for (const parentReference of [{}, { driveId: another.id }, { driveId: drive.id, driveType: "personal" },
    { driveId: drive.id, shareId: "share" }]) {
    f.replies.push({ value: [{ ...markerRow, parentReference }], "@odata.deltaLink": path + "?token=NextSet" });
    await assert.rejects(read(driveId, page.cursor), { code: "unavailable" });
    assert.equal(f.requests.at(-1)?.url, next);
  }
  const ordinary = { ...markerRow, parentReference: { driveId: drive.id, driveType: "business" } };
  f.replies.push({ value: [ordinary], "@odata.deltaLink": path + "?token=NextSet" });
  assert.ok((await read(driveId, page.cursor)).deltaCursor);
  assert.ok(f.requests.slice(3).every(request => request.url === next));
  assert.ok(f.trace.slice(3).every(authority => authority === op));
  assert.equal(f.requests.length, 8);
});

for (const target of ["me", "users"]) {
  test(target + " default drive lookups verify the root twice and return metadata without conferring authority", async t => {
    const f = fixture(t);
    const { driveId } = await f.select();
    f.replies.push(rootRow);
    const rootId = ref(await f.read("files.drive.root.get", { driveId }));
    const args = { driveId, rootId };
    const prefix = "files.owner." + target + ".";
    const path = graph + "/beta/" + (target === "me" ? "me" : "users/" + identity.oid) + "/drive/root";
    const count = f.saved.size;
    const scoped = (row: object) => f.replies.push(rootRow, row, rootRow);
    const name = "Project plan.docx";
    scoped({ ...file, name });
    assert.deepEqual((await f.read(prefix + "byName", { ...args, name })).items, [{ name, size: file.size }]);
    assert.equal(f.requests.at(-2)?.url.split("?")[0], path + ":/Project%20plan.docx");
    const q = "O'Brien";
    scoped({ value: [file] });
    assert.deepEqual((await f.read(prefix + "search", { ...args, q })).items, [{ name: file.name, size: file.size }]);
    assert.equal(f.requests.at(-2)?.url.split("?")[0], path + "/search(q='O%27%27Brien')");
    assert.equal(f.requests.at(-3)?.url, f.requests.at(-1)?.url);
    const calls = f.requests.length;
    for (const name of ["../doc.txt", "doc%2F.txt", "a.exe", "x.xlsx:/content"]) {
      await assert.rejects(f.read(prefix + "byName", { ...args, name }));
    }
    for (const q of ["*", "a'&$expand=file", "a/b", "x%2f"]) await assert.rejects(f.read(prefix + "search", { ...args, q }));
    await assert.rejects(f.read(prefix + "search", { ...args, q, userId: identity.oid }));
    await assert.rejects(f.read(prefix + "search", { ...args, q, rootId: "root" }));
    assert.equal(f.requests.length, calls);
    scoped({ ...file, name: name.toUpperCase() });
    await assert.rejects(f.read(prefix + "byName", { ...args, name }));
    for (const patch of [{ remoteItem: {} }, { sharepointIds: { ...realm, listId: crypto.randomUUID() } },
      { parentReference: { ...parent, driveId: "b!other" } }, { parentReference: { ...parent, id: "other" } }]) {
      scoped({ value: [{ ...file, ...patch }] });
      await assert.rejects(f.read(prefix + "search", { ...args, q }));
    }
    f.replies.push(rootRow, { value: [file] }, { ...rootRow, id: "changed" });
    await assert.rejects(f.read(prefix + "search", { ...args, q }));
    assert.equal(f.saved.size, count);
    assert.equal(f.replies.length, 0);
  });
}

const counts = { access: { actionCount: 12, actorCount: 4 } };
const seven = { access: { actionCount: 3, actorCount: 1 } };
const at = "2026-01-23T14:00:00Z";
const recorded = "2026-01-23T16:00:00Z";
for (const { right, transport } of metricReads) {
  test(right.id + " limits the clock or window to its selected resource", async t => {
    const f = fixture(t);
    const selected = await f.select();
    const item = transport.path.includes("/items/");
    const args = item ? selected : { driveId: selected.driveId };
    const single = transport.paging === "single";
    const access = transport.version === "beta" ? { allTime: counts, lastSevenDays: seven } :
      right.id.endsWith(".allTime") ? counts : seven;
    const expected = single ? access : transport.version === "beta" ? { times: { recordedDateTime: recorded } } :
      { activityDateTime: at };
    const hidden = { actor: { name: "private" }, action: { comment: "private" }, id: "raw", webUrl: "private" };
    const row = single ? { ...hidden, ...access } :
      { ...hidden, times: { recordedTime: recorded, observedDateTime: at }, activityDateTime: at };
    const body = single ? row : { value: [row] };
    const stored = f.saved.size;
    const denied = { ...f.grant, rights: f.grant.rights.filter(r => r.id !== right.id) };
    await assert.rejects(f.reader.read(denied, right.id, args));
    await assert.rejects(f.read(right.id, { ...args, driveId: drive.id }));
    assert.equal(f.requests.length, 2);
    const push = (body: object) => f.replies.push(...(item ? [file, body, file] : [body]));
    push(body);
    assert.deepEqual((await f.read(right.id, args)).items, [expected]);
    const route = graph + "/" + transport.version + "/drives/b!drive" + (item ? "/items/Selected" : "") +
      (single ? "/analytics" + (transport.version === "beta" ? "" : "/" + right.id.split(".").at(-1)) : "/activities");
    assert.equal(f.requests[item ? 3 : 2]?.url, route);
    assert.deepEqual(f.trace.slice(2), item ? [right.id, right.id, right.id] : [right.id]);
    assert.equal(f.saved.size, stored);
    if (item) {
      f.replies.push(file, body, { ...file, eTag: "changed" });
      await assert.rejects(f.read(right.id, args));
    }
    if (single) {
      const invalid = { ...counts, incompleteData: { wasThrottled: true } };
      push(transport.version === "beta" ? { allTime: counts, lastSevenDays: invalid } : invalid);
      await assert.rejects(f.read(right.id, args));
    } else {
      push({ value: [row], "@odata.nextLink": route.replace("b!drive", "b!other") + "?$skiptoken=secret" });
      await assert.rejects(f.read(right.id, args));
      push({ value: Array(11).fill(row) });
      await assert.rejects(f.read(right.id, args));
    }
  });
}

test("stable statistics reject mixed windows, bad counts and ambiguous envelopes", async t => {
  const f = fixture(t);
  const args = await f.select();
  const op = "files.owner.drives.allTime";
  f.replies.push(file, { allTime: counts }, file);
  assert.deepEqual((await f.read(op, args)).items, [counts]);
  for (const invalid of [{ lastSevenDays: seven }, { ...counts, allTime: counts }, { access: { actorCount: 3, actionCount: 2 } },
    { access: { actorCount: -1, actionCount: 1 } }, { access: { actorCount: 0, actionCount: 1.2 } }]) {
    f.replies.push(file, invalid, file);
    await assert.rejects(f.read(op, args));
  }
});

test("activity reads reject identity data in place of a timestamp and ambiguous recording clocks", async t => {
  const f = fixture(t);
  const { driveId } = await f.select();
  const op = "files.owner.drives.driveRecorded";
  f.replies.push({ value: [{ times: { recordedDateTime: recorded } }] });
  assert.deepEqual((await f.read(op, { driveId })).items, [{ times: { recordedDateTime: recorded } }]);
  for (const times of [{ recordedDateTime: "private person" }, { recordedTime: recorded, recordedDateTime: at }, { observedDateTime: at }]) {
    f.replies.push({ value: [{ times }] });
    await assert.rejects(f.read(op, { driveId }));
  }
});
