import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { roleReads, selectorReads } from "../../src/reads/file-selectors.ts";
import { defineRead } from "../../src/contracts.ts";
import { exampleDriveId as drive } from "../../src/drive-example.ts";
import { defaultSpecs, libraryHistorySpecs, librarySpecs, navigationSpecs } from "../../src/file-locations.ts";
import { defaultItemReads, libraryHistoryReads, locationReads, navigationReads } from "../../src/reads/file-locations.ts";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { reads as sites } from "../../src/reads/sharepoint.ts";
import { reads as teams } from "../../src/reads/teams.ts";
import { itemGet, listDrives, rootChildren, textDownload } from "../../src/reads/files.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const tid = "11111111-2222-4333-8444-555555555555";
const id = "22222222-2222-4333-8444-555555555555";
const other = "33333333-2222-4333-8444-555555555555";
const sharepointIds = { tenantId: tid, siteId: id, webId: other, listId: "44444444-2222-4333-8444-555555555555" };
const site = { id: "example.sharepoint.com," + id + "," + other, sharepointIds };
const driveRow = { id: drive, name: "Reports", driveType: "documentLibrary", sharepointIds, webUrl: "hidden" };
const parent = { driveId: drive, driveType: driveRow.driveType, siteId: id, id: "root", path: "/drives/" + drive + "/root:" };
const summary = { name: "Summary", size: 12, lastModifiedDateTime: null };
const row = { ...summary, parentReference: parent, sharepointIds, id: "hidden", "@microsoft.graph.downloadUrl": "hidden" };
const team = { id, tenantId: tid, displayName: "Team", isArchived: false };
const group = { id, "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"], displayName: "Group" };
const pass = { value: [team] };
const contracts = [...[...roleReads, ...selectorReads].filter(r => r.transport.target === "groups" || r.transport.target === "sites"), ...libraryHistoryReads, ...defaultItemReads, ...locationReads, ...navigationReads, rootChildren, listDrives, itemGet, textDownload, groupMembership,
  ...teams.filter(r => r.operation.op === "teams.joined"),
  ...sites.filter(r => ["sharepoint.sites.root", "sharepoint.sites.get"].includes(r.operation.op))];

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data, _expires, check) {
      check();
      const key = String(records.size + 1).padStart(30, "a");
      records.set(key, data);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, contracts);
  const authorities: string[] = [], calls: URL[] = [], queue: unknown[] = [];
  const grant: GraphGrant = {
    identity: { tid, oid: other }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: contracts.map(r => r.right),
    recheck() {}, async dispatch(id, prepare) { authorities.push(id); return prepare("synthetic")(); },
  };
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    const url = new URL(req.url);
    calls.push(url);
    const data = queue.shift();
    return Response.json(typeof data === "function" ? data(url) : data);
  });
  const read = (op: string, args: object = {}, cursor?: string) => reader.read(grant, op, args, cursor);
  const first = async (op: string, args: object = {}) => (await read(op, args)).items[0]?.id;
  return { records, calls, grant, queue, authorities, first, read, reader };
}

test("team libraries require current direct membership in the same tenant on both sides of each page", async t => {
  const { read, first, calls, authorities, queue, records, grant, reader } = fixture(t);
  queue.push({ value: [team, { ...team, id: other }] });
  const [a, b] = (await read("teams.joined")).items;
  const teamId = a?.id;
  queue.push(pass, { value: [driveRow] }, pass);
  const driveId = await first("files.teams.libraries", { teamId });
  assert.match(String(driveId), /^ref_/);
  assert.deepEqual(authorities.slice(-3), ["teams.joined", "files.teams.libraries", "teams.joined"]);
  assert.equal(calls[2]?.pathname, "/beta/groups/" + id + "/drives");
  assert.equal(calls[2]?.searchParams.get("$select"), "id,name,driveType,sharepointIds");
  const args = { teamId, driveId };
  for (const input of [{ teamId: id, driveId }, { teamId: b?.id, driveId }, { teamId, driveId: drive }]) {
    await assert.rejects(read("files.teams.root", input), { code: "invalid_arguments" });
  }
  await assert.rejects(read("files.drive.root.children.list", { driveId }), { code: "invalid_arguments" });
  await assert.rejects(read("files.shared.root", { groupId: teamId, driveId }), { code: "invalid_arguments" });
  for (const remove of ["teams.joined", "files.teams.libraries"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== remove) },
      "files.teams.root", args), { code: "unavailable" });
  }
  assert.equal(calls.length, 4);
  queue.push(pass, (url: URL) => ({ value: [row], "@odata.nextLink": url.href + "&$skiptoken=more" }), pass);
  const page = await read("files.teams.root", args);
  assert.deepEqual(page.items, [summary]);
  assert.ok(page.cursor);
  assert.equal(calls[5]?.pathname, "/v1.0/drives/" + drive + "/root/children");
  assert.doesNotMatch(JSON.stringify(page), /hidden|sharepointIds|driveId|root:/);
  queue.push(pass, { value: [row] }, { value: [] });
  await assert.rejects(read("files.teams.root", args, page.cursor), { code: "unavailable" });
  queue.push({ value: [{ ...team, tenantId: other }] });
  await assert.rejects(read("files.teams.libraries", { teamId }), { code: "unavailable" });
  assert.equal(records.size, 3);
  assert.equal(queue.length, 0);
});

test("a shared group drive uses a Unified group, never a team or an external share pointer", async t => {
  const { read, first, authorities, queue, calls } = fixture(t);
  const membership = { value: [group] };
  queue.push(membership, membership, driveRow, membership, membership, { value: [row] }, membership);
  const groupId = await first("mail.groups.memberships");
  const driveId = await first("files.shared.library", { groupId });
  assert.deepEqual((await read("files.shared.root", { groupId, driveId })).items, [summary]);
  assert.equal(calls[2]?.pathname, "/beta/groups/" + id + "/drive");
  assert.deepEqual(authorities.slice(-3), ["mail.groups.memberships", "files.shared.root", "mail.groups.memberships"]);
  assert.ok(calls.every(call => call.hostname === "graph.microsoft.com" && !/shares|sharedWithMe|content/.test(call.pathname)));
  queue.push({ value: [{ ...group, groupTypes: [] }] });
  await assert.rejects(read("files.shared.root", { groupId, driveId }), { code: "provider_error" });
  assert.equal(calls.length, 8);
});

test("site libraries bind collection, web, library and tenant on both producers and every child", async t => {
  const { read, first, queue, records, calls } = fixture(t);
  queue.push(site, site, driveRow, { value: [driveRow] });
  const entry = await first("sharepoint.sites.root");
  await assert.rejects(read("files.sharepoint.default", { siteId: entry }), { code: "invalid_arguments" });
  const siteId = await first("sharepoint.sites.get", { siteId: entry });
  for (const op of ["files.sharepoint.default", "files.sharepoint.libraries"]) {
    const driveId = await first(op, { siteId });
    assert.match(String(driveId), /^ref_/);
    assert.equal(calls.at(-1)?.searchParams.get("$select"), "id,name,driveType,sharepointIds");
  }
  queue.push(driveRow, { value: [row] });
  const driveId = await first("files.sharepoint.default", { siteId });
  const args = { siteId, driveId };
  assert.deepEqual((await read("files.sharepoint.root", args)).items, [summary]);
  const count = records.size;
  for (const change of [{ tenantId: other }, { siteId: other }, { webId: id }, { listId: undefined }]) {
    queue.push({ ...driveRow, sharepointIds: { ...sharepointIds, ...change } });
    await assert.rejects(read("files.sharepoint.default", { siteId }), { code: "provider_error" });
  }
  for (const change of [{ driveType: "business" }, { system: {} }, { remoteItem: {} }]) {
    queue.push({ ...driveRow, ...change });
    await assert.rejects(read("files.sharepoint.default", { siteId }), { code: "provider_error" });
  }
  for (const change of [{ remoteItem: {} }, { deleted: {} }, { malware: {} }, { sharepointIds: { ...sharepointIds, listId: other } },
    ...[{ siteId: other }, { sharepointIds: { tenantId: other } }, { driveId: "b!other" }, { shareId: "hidden" }, { path: parent.path + "/other" },
      { driveType: "business" }].map(patch => ({ parentReference: { ...parent, ...patch } }))]) {
    queue.push({ value: [row, { ...row, ...change }] });
    await assert.rejects(read("files.sharepoint.root", args), { code: "provider_error" });
  }
  assert.equal(records.size, count);
});

test("the compiler refuses any unreviewed authority, route, location, selector or projection", () => {
  assert.equal(locationReads.length, 7);
  for (const spec of [...librarySpecs(), ...navigationSpecs(), ...defaultSpecs(), ...libraryHistorySpecs()]) {
    const example = Object.fromEntries(Object.keys(spec.args ?? {}).map(key => [key,
      key === "driveId" ? drive : key === "siteId" ? site.id : key === "versionId" ? "2.0" : id]));
    const full = { ...spec, label: { en: "Test", ja: "Test", es: "Test" }, source: "Files", terms: "library",
      description: "Test", example };
    assert.doesNotThrow(() => defineRead(full));
    for (const change of [{ scope: "Files.Read.All" }, { path: "/shares/{item-id}" }, { library: undefined },
      { fields: { webUrl: "string" } as const }, { consumes: {} }, { op: "files.unreviewed" }]) {
      assert.throws(() => defineRead({ ...full, ...change }));
    }
  }
});

const folder = { ...row, id: "folder1", name: "Quarter One", folder: { childCount: 1, hidden: true },
  sharepointIds: { ...sharepointIds, listItemUniqueId: id } };
const folderParent = { ...parent, id: folder.id, path: parent.path + "/Quarter%20One" };
const nested = { ...folder, id: "folder2", name: "Reports", parentReference: folderParent,
  sharepointIds: { ...sharepointIds, listItemUniqueId: other } };
const leaf = { ...row, id: "file1", name: "Summary.pdf", file: { mimeType: "hidden" },
  sharepointIds: { ...sharepointIds, listItemUniqueId: tid }, createdDateTime: "2026-01-01T00:00:00Z",
  parentReference: { ...parent, id: nested.id, path: folderParent.path + "/Reports" } };

async function siteLibrary(f: ReturnType<typeof fixture>) {
  f.queue.push(site, site, driveRow);
  const siteId = await f.first("sharepoint.sites.get", { siteId: await f.first("sharepoint.sites.root") });
  const driveId = await f.first("files.sharepoint.default", { siteId });
  return { siteId, driveId };
}

test("sealed SharePoint folders can be traversed repeatedly without exposing a provider ID, path or content", async t => {
  const f = fixture(t);
  const { first, queue, read, records, calls } = f;
  const args = await siteLibrary(f);
  queue.push({ value: [folder] }, (url: URL) => ({ value: [], "@odata.nextLink": url.href + "&$skiptoken=more" }),
    { value: [nested] }, { value: [leaf] }, leaf);
  const [top] = (await read("files.sharepoint.browse", args)).items;
  assert.match(String(top?.id), /^ref_/);
  assert.deepEqual(top, { ...summary, name: folder.name, id: top?.id, folder: { childCount: 1 } });
  const next = { ...args, driveItemId: top?.id };
  const page = await read("files.sharepoint.children", next);
  assert.ok(page.cursor);
  const second = (await read("files.sharepoint.children", next, page.cursor)).items[0]?.id;
  const ref = await first("files.sharepoint.children", { ...args, driveItemId: second });
  assert.match(String(ref), /^ref_/);
  const exact = { ...args, driveItemId: ref };
  assert.deepEqual((await read("files.sharepoint.get", exact)).items, [
    { ...summary, id: ref, name: leaf.name, createdDateTime: leaf.createdDateTime },
  ]);
  assert.deepEqual(calls.slice(3).map(url => url.pathname.split(drive).at(-1)),
    ["/root/children", "/items/folder1/children", "/items/folder1/children", "/items/folder2/children", "/items/file1"]);
  assert.match(calls.at(-1)!.searchParams.get("$select")!, /remoteItem/);
  assert.doesNotMatch(JSON.stringify([...records.values()]), /hidden|Quarter|Reports|Summary|microsoft.graph.downloadUrl/);
  await assert.rejects(read("files.sharepoint.children", exact), { code: "invalid_arguments" });
  await assert.rejects(read("files.sharepoint.get", { ...exact, driveItemId: leaf.id }), { code: "invalid_arguments" });
  await assert.rejects(read("files.sharepoint.children", { ...args, driveItemId: second }, page.cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 8);
});

test("item and folder evidence fail closed on conflicting paths, aliases, library changes or authority loss", async t => {
  const f = fixture(t);
  const { first, queue, read, records, calls, reader, grant } = f;
  const args = await siteLibrary(f);
  queue.push({ value: [folder] });
  const target = { ...args, driveItemId: await first("files.sharepoint.browse", args) };
  const count = records.size;
  for (const change of [{ id: "root" }, { id: parent.id }, { remoteItem: {} }, { package: {} }, { file: {} },
    { folder: { childCount: -1 } }, { sharepointIds }, { name: "../elsewhere" }, { pendingOperations: {} },
    { parentReference: { ...parent, path: folderParent.path } }]) {
    queue.push({ value: [{ ...folder, ...change }] });
    await assert.rejects(read("files.sharepoint.browse", args), { code: "provider_error" });
  }
  queue.push({ value: [folder, folder] });
  await assert.rejects(read("files.sharepoint.browse", args), { code: "provider_error" });
  for (const change of [{ id: other }, { driveId: drive + "2" }, { shareId: "external" }, { path: parent.path },
    { path: parent.path + "/Other" }, { path: parent.path + "/a%2fb" }, { name: "Other" }, { siteId: other }]) {
    queue.push({ value: [{ ...nested, parentReference: { ...folderParent, ...change } }] });
    await assert.rejects(read("files.sharepoint.children", target), { code: "provider_error" });
  }
  for (const change of [{ id: other }, { name: "Other" }, { remoteItem: {} }, { parentReference: { ...parent, id: "another" } },
    { sharepointIds: { ...folder.sharepointIds, listItemUniqueId: other } },
    { sharepointIds: { ...folder.sharepointIds, listId: other } }, { folder: undefined, file: {} }]) {
    queue.push({ ...folder, createdDateTime: leaf.createdDateTime, ...change });
    await assert.rejects(read("files.sharepoint.get", target), { code: "provider_error" });
  }
  assert.equal(records.size, count);
  queue.push({ ...driveRow, sharepointIds: { ...sharepointIds, listId: other } });
  const driveId = await first("files.sharepoint.default", { siteId: args.siteId });
  const before = calls.length;
  await assert.rejects(read("files.sharepoint.get", { ...target, driveId }), { code: "invalid_arguments" });
  for (const remove of ["sharepoint.sites.get", "files.sharepoint.default", "files.sharepoint.browse"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== remove) },
      "files.sharepoint.children", target), { code: "unavailable" });
  }
  assert.equal(calls.length, before);
});

test("matching team, group and home IDs confer no authority across locations or for downloads", async t => {
  const { queue, read, first, calls, authorities } = fixture(t);
  const members = { value: [group] };
  queue.push(pass, pass, { value: [driveRow] }, pass, pass, { value: [folder] }, pass);
  const teamId = await first("teams.joined");
  const teamArgs = { teamId, driveId: await first("files.teams.libraries", { teamId }) };
  const teamItem = await first("files.teams.browse", teamArgs);
  queue.push(members, members, driveRow, members, members, { value: [folder] }, members);
  const groupId = await first("mail.groups.memberships");
  const groupArgs = { groupId, driveId: await first("files.shared.library", { groupId }) };
  const groupItem = await first("files.shared.browse", groupArgs);
  queue.push({ value: [{ ...driveRow, driveType: "business", owner: { user: { id: other } } }] }, { value: [folder] });
  const driveId = await first("files.drives.list");
  const homeItem = await first("files.drive.root.children.list", { driveId });
  const before = calls.length;
  for (const driveItemId of [teamItem, homeItem]) {
    await assert.rejects(read("files.shared.get", { ...groupArgs, driveItemId }), { code: "invalid_arguments" });
  }
  for (const driveItemId of [teamItem, groupItem]) {
    for (const op of ["files.drive.item.get", "files.textDownload"]) {
      await assert.rejects(read(op, { driveId, driveItemId }), { code: "invalid_arguments" });
    }
  }
  await assert.rejects(read("files.teams.children", { ...teamArgs, driveItemId: groupItem }), { code: "invalid_arguments" });
  assert.equal(calls.length, before);
  queue.push(pass, { value: [nested] }, { value: [] });
  await assert.rejects(read("files.teams.children", { ...teamArgs, driveItemId: teamItem }), { code: "unavailable" });
  assert.deepEqual(authorities.slice(-3), ["teams.joined", "files.teams.children", "teams.joined"]);
  queue.push(members, { ...folder, createdDateTime: leaf.createdDateTime }, members);
  assert.equal(await first("files.shared.get", { ...groupArgs, driveItemId: groupItem }), groupItem);
  assert.deepEqual(authorities.slice(-3), ["mail.groups.memberships", "files.shared.get", "mail.groups.memberships"]);
  assert.ok(calls.every(call => !/shares|sharedWithMe|content/.test(call.pathname)));
  assert.equal(queue.length, 0);
});

test("default site aliases check the default issuer, entry seal, parent path and every continuation", async t => {
  const f = fixture(t);
  const { first, queue, read, records, calls } = f;
  const library = await siteLibrary(f);
  queue.push({ value: [folder] }, { ...folder, createdDateTime: leaf.createdDateTime },
    (url: URL) => ({ value: [nested], "@odata.nextLink": url.href + "&$skipToken=more" }));
  const args = { ...library, driveItemId: await first("files.sharepoint.browse", library) };
  const count = records.size;
  const detail = await read("files.sharepoint.default.get", args);
  assert.equal(detail.items[0]?.id, args.driveItemId);
  const list = "files.sharepoint.default.children";
  const page = await read(list, args);
  assert.ok(page.cursor);
  assert.deepEqual(page.items, [{ ...summary, name: nested.name, folder: { childCount: 1 } }]);
  assert.equal(records.size, count + 1);
  assert.equal(decodeURIComponent(calls.at(-1)!.pathname), "/beta/sites/" + site.id + "/drive/items/folder1/children");
  assert.ok(calls.at(-1)!.searchParams.get("$select")?.split(",").includes("id"));
  queue.push({ value: [{ ...nested, parentReference: { ...folderParent, driveId: "b!different" } }] });
  await assert.rejects(read(list, args, page.cursor), { code: "provider_error" });
  for (const change of [{ parentReference: { ...folderParent, path: parent.path + "/Other" } },
    { sharepointIds: { ...nested.sharepointIds, listId: id } }, { remoteItem: {} }]) {
    queue.push({ value: [{ ...nested, ...change }] });
    await assert.rejects(read(list, args), { code: "provider_error" });
  }
  queue.push({ value: [driveRow] }, { value: [folder] });
  const driveId = await first("files.sharepoint.libraries", { siteId: args.siteId });
  const driveItemId = await first("files.sharepoint.browse", { siteId: args.siteId, driveId });
  const before = calls.length;
  await assert.rejects(read(list, { ...args, driveId, driveItemId }), { code: "invalid_arguments" });
  await assert.rejects(read(list, { ...args, driveItemId: folder.id }), { code: "invalid_arguments" });
  assert.equal(calls.length, before);
});

test("default group aliases retain direct membership through metadata release and emit no new selectors", async t => {
  const { read, first, authorities, queue, calls, records } = fixture(t);
  const m = { value: [group] };
  queue.push(m, m, driveRow, m, m, { value: [folder] }, m);
  const groupId = await first("mail.groups.memberships");
  const driveId = await first("files.shared.library", { groupId });
  const driveItemId = await first("files.shared.browse", { groupId, driveId });
  const args = { groupId, driveId, driveItemId };
  const item = { ...folder, createdDateTime: leaf.createdDateTime };
  const count = records.size;
  queue.push(m, item, m, m, { value: [nested] }, m);
  assert.equal(await first("files.shared.default.get", args), driveItemId);
  assert.deepEqual((await read("files.shared.default.children", args)).items,
    [{ ...summary, name: nested.name, folder: { childCount: 1 } }]);
  assert.equal(calls.at(-2)?.pathname, "/beta/groups/" + id + "/drive/items/folder1/children");
  assert.deepEqual(authorities.slice(-3), ["mail.groups.memberships", "files.shared.default.children", "mail.groups.memberships"]);
  queue.push(m, item, { value: [] });
  await assert.rejects(read("files.shared.default.get", args), { code: "provider_error" });
  queue.push(m, { ...item, name: "Replaced" }, m);
  await assert.rejects(read("files.shared.default.get", args), { code: "provider_error" });
  assert.equal(records.size, count);
});

for (const library of ["shared", "sharepoint"]) {
  test(library + " checks the selected file before and after version reads and binds each issued version to its entry", async t => {
    const f = fixture(t);
    const { queue, first, read, records, calls } = f;
    const groupProof = library === "shared" ? [{ value: [group] }] : [];
    const enqueue = (...responses: unknown[]) => queue.push(...groupProof, ...responses, ...groupProof);
    const prefix = "files." + library + ".";
    const groupArgs = async () => {
      queue.push(...groupProof);
      const groupId = await first("mail.groups.memberships");
      enqueue(driveRow);
      return { groupId, driveId: await first("files.shared.library", { groupId }) };
    };
    const location = library === "shared" ? await groupArgs() : await siteLibrary(f);
    const file = { ...leaf, parentReference: parent };
    enqueue({ value: [file, folder] });
    const listed = await read(prefix + "browse", location);
    const args = { ...location, driveItemId: listed.items[0]?.id };
    const version = { id: "2.0", size: 27, lastModifiedDateTime: leaf.createdDateTime };
    const versions = prefix + "default.versions";
    enqueue(file, { value: [{ ...version, lastModifiedBy: "hidden", "@microsoft.graph.downloadUrl": "hidden" }] }, file);
    const page = await read(versions, args);
    const versionId = page.items[0]?.id;
    assert.match(String(versionId), /^ref_/);
    assert.deepEqual(page.items, [{ ...version, id: versionId }]);
    const detail = prefix + "default.version";
    const selected = { ...args, versionId };
    enqueue(file, version, file);
    assert.deepEqual((await read(detail, selected)).items, page.items);
    const last = calls.slice(-3 - groupProof.length).slice(0, 3);
    assert.equal(last[0]?.href, last[2]?.href);
    assert.equal(last[1]?.pathname, last[0]?.pathname + "/versions/2.0");
    assert.equal(last[1]?.search, "");
    assert.ok(last[0]?.searchParams.get("$select")?.includes("sharepointIds"));
    const before = calls.length;
    await assert.rejects(read(detail, { ...args, versionId: "2.0" }));
    await assert.rejects(read(versions, { ...location, driveItemId: listed.items[1]?.id }));
    assert.equal(calls.length, before);
    const count = records.size;
    queue.push(...groupProof, file, { value: [version] }, { ...file, name: "renamed" });
    await assert.rejects(read(versions, args));
    assert.equal(records.size, count);
    enqueue(file, { ...version, id: "1.0" }, file);
    await assert.rejects(read(detail, selected));
    assert.equal(queue.length, 0);
  });

  test(library + " default-library feed checks both drive probes and keeps changes local to the sealed series", async t => {
    const f = fixture(t);
    const { queue, first, read, records, calls } = f;
    const m = { value: [group] };
    const isGroup = library === "shared";
    if (isGroup) queue.push(m, m, driveRow, m);
    const groupId = isGroup && await first("mail.groups.memberships");
    const location = isGroup ? { groupId, driveId: await first("files.shared.library", { groupId }) } : await siteLibrary(f);
    const op = "files." + library + ".default.delta";
    const base = "https://graph.microsoft.com/beta/" +
      (isGroup ? "groups/" + id : "sites/" + encodeURIComponent(site.id)) + "/drive";
    const link = base + "/root/delta?token=next";
    const page = { value: [{ ...row, parentReference: { ...parent, path: undefined } }], "@odata.nextLink": link };
    const probe = isGroup ? [m] : [];
    const enqueue = (envelope: unknown) => queue.push(...probe, driveRow, envelope, driveRow, ...probe);
    enqueue(page);
    const result = await read(op, location);
    assert.ok(result.cursor && !result.complete);
    assert.ok(!JSON.stringify(result).includes("hidden"));
    const change = result.items[0]!;
    assert.match(String(change.marker), /^change_/);
    assert.deepEqual(change, { marker: change.marker, removed: false, name: row.name });
    const last = calls.slice(-3 - probe.length).slice(0, 3);
    assert.equal(last[0]?.href, last[2]?.href);
    assert.equal(last[0]?.href.split("?")[0], base);
    assert.equal(last[1]?.searchParams.get("$select"), "id,name,parentReference,remoteItem,deleted,root,sharepointIds");
    enqueue({ value: [{ id: row.id, deleted: {} }], "@odata.deltaLink": base + "/root/delta(token='fresh')" });
    const next = await read(op, location, result.cursor);
    assert.ok(next.deltaCursor && next.complete);
    assert.deepEqual(next.items, [{ marker: change.marker, removed: true, name: null }]);
    const count = records.size;
    queue.push(...probe, driveRow, page, { ...driveRow, sharepointIds: { ...sharepointIds, listId: other } });
    await assert.rejects(read(op, location, next.deltaCursor));
    assert.equal(queue.length, 0);
    for (const change of [{ parentReference: null }, { remoteItem: {} }, { sharepointIds: { ...sharepointIds, tenantId: other } },
      { parentReference: { ...parent, driveType: "business" } }, { parentReference: { ...parent, siteId: other } }]) {
      enqueue({ ...page, value: [{ ...row, ...change }] });
      await assert.rejects(read(op, location));
    }
    assert.equal(records.size, count);
    assert.equal(queue.length, 0);
  });
}

for (const bucket of ["shared", "sharepoint"]) {
  test(bucket + " search and root-name selectors require the selected default library without issuing fresh handles", async t => {
    const f = fixture(t);
    const { first, queue, calls, read, records } = f;
    const shared = bucket === "shared";
    const member = { value: [group] };
    if (shared) queue.push(member, member, driveRow, member);
    const groupId = shared && await first("mail.groups.memberships");
    const location = shared ? { groupId, driveId: await first("files.shared.library", { groupId }) } : await siteLibrary(f);
    const prefix = "files." + bucket + ".default.";
    const expected = shared ? "/beta/groups/" + id : "/beta/sites/" + site.id;
    const name = "Plan.txt";
    const file = { ...leaf, name, parentReference: parent };
    const guard = shared ? [member] : [];
    const page = (data: object) => queue.push(...guard, driveRow, data, driveRow, ...guard);
    const count = records.size;
    page(file);
    assert.deepEqual((await read(prefix + "byName", { ...location, name })).items, [{ name, size: file.size }]);
    assert.equal(decodeURIComponent(calls.at(-2 - guard.length)!.pathname), expected + "/drive/root:/Plan.txt");
    page({ value: [nested] });
    const search = () => read(prefix + "search", { ...location, q: "Reports" });
    assert.deepEqual((await search()).items, [{ name: nested.name, size: nested.size }]);
    assert.equal(decodeURIComponent(calls.at(-2 - guard.length)!.pathname), expected + "/drive/root/search(q='Reports')");
    page({ ...file, parentReference: folderParent });
    await assert.rejects(read(prefix + "byName", { ...location, name }));
    for (const change of [{ remoteItem: {} }, { parentReference: { ...parent, driveId: "b!other" } },
      { sharepointIds: { ...sharepointIds, tenantId: other } }]) {
      page({ value: [{ ...file, ...change }] });
      await assert.rejects(search());
    }
    queue.push(...guard, driveRow, { value: [file] }, { ...driveRow, id: "b!other" });
    await assert.rejects(search());
    if (shared) {
      queue.push(member, driveRow, { value: [file] }, driveRow, { value: [] });
      await assert.rejects(search());
    }
    assert.equal(queue.length, 0);
    assert.equal(records.size, count);
  });
}

for (const library of ["shared", "sharepoint"]) {
  test(library + " checks direct access to the selected library file before releasing only its current roles", async t => {
    const f = fixture(t);
    const { first, read, queue, calls, records } = f;
    const shared = library === "shared";
    const member = { value: [group] };
    if (shared) queue.push(member, member, driveRow, member);
    const groupId = shared && await first("mail.groups.memberships");
    const scope = shared ? { groupId, driveId: await first("files.shared.library", { groupId }) } : await siteLibrary(f);
    const prefix = "files." + library + ".";
    const checks = shared ? [member] : [];
    const file = { ...leaf, parentReference: parent };
    queue.push(...checks, { value: [file, folder] }, ...checks);
    const listed = await read(prefix + "browse", scope);
    const folderId = listed.items[1]?.id;
    const args = { ...scope, driveItemId: listed.items[0]?.id };
    const permission = { id: "1", roles: ["read"], grantedToV2: { user: "hidden" }, shareId: "hidden", link: { webUrl: "hidden" } };
    const enqueue = (row: object) => queue.push(...checks, file, row, file, ...checks);
    const list = prefix + "default.roles";
    const one = prefix + "default.permission";
    enqueue({ value: [permission] });
    const page = await read(list, args);
    const permissionId = page.items[0]?.id;
    assert.match(String(permissionId), /^ref_/);
    assert.deepEqual(page.items, [{ id: permissionId, roles: ["read"] }]);
    assert.equal(calls.at(-2 - checks.length)?.searchParams.get("$select"), "id,roles");
    const selected = { ...args, permissionId };
    const before = calls.length;
    await assert.rejects(read(one, { ...args, permissionId: "1" }));
    await assert.rejects(read(list, { ...scope, driveItemId: folderId }));
    assert.equal(calls.length, before);
    enqueue(permission);
    assert.deepEqual((await read(one, selected)).items, page.items);
    assert.ok(calls.at(-2 - checks.length)?.pathname.endsWith("/drive/items/file1/permissions/1"));
    const saved = records.size;
    queue.push(...checks, file, { value: [permission] }, { ...file, name: "changed" });
    await assert.rejects(read(list, args));
    enqueue({ ...permission, id: "other" });
    await assert.rejects(read(one, selected));
    if (shared) {
      queue.push(member, file, permission, file, { value: [] });
      await assert.rejects(read(one, selected));
    }
    assert.equal(records.size, saved);
    assert.equal(queue.length, 0);
  });
}
