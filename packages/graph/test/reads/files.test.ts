import { exampleDriveId as drive } from "../../src/drive-example.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { buildOnlyReads, itemVersions, officeReads, pendingRootReads, reads } from "../../src/reads/files.ts";

function at(index: number) {
  const read = reads[index];
  assert.ok(read);
  return read;
}
const list = at(0);
const root = at(1);
const item = at(2);
const children = at(3);
const oid = "11111111-2222-4333-8444-555555555555";
const owned = { id: drive, name: "OneDrive", driveType: "personal", owner: { user: { id: oid } } };

test("eight shared Files reads, each a documented GET with Files.Read", () => {
  assert.equal(reads.length, 8);
  for (const read of reads) {
    assert.equal(read.transport.method, "GET");
    assert.deepEqual(read.right.scopes, ["Files.Read"]);
  }
  assert.equal(trustedReads(reads).length, 8);
});

test("files.drives.list selects owner and driveType and projects only declared fields", () => {
  const { url, project } = list.plan({}, { oid });
  assert.equal(url.pathname, "/v1.0/me/drives");
  const select = url.searchParams.get("$select")?.split(",") ?? [];
  for (const name of ["id", "name", "driveType", "owner"]) assert.ok(select.includes(name), name);
  assert.deepEqual(project(owned), { id: drive, name: "OneDrive", driveType: "personal" });
  assert.throws(() => project({ ...owned, owner: { user: { id: "99999999-0000-4000-8000-000000000000" } } }), { message: "provider_error" });
  assert.throws(() => project({ ...owned, id: "s!1020101jlkjl12lx" }), { message: "provider_error" });
});

test("root children binds the drive and rejects remote or foreign-drive rows", () => {
  const { url, project } = root.plan({ driveId: drive });
  assert.equal(url.pathname, "/v1.0/drives/" + drive + "/root/children");
  const local = { id: "01ABC", name: "a.xlsx", size: 10, parentReference: { driveId: drive }, remoteItem: null };
  assert.deepEqual(project(local), { id: "01ABC", name: "a.xlsx", size: 10 });
  assert.throws(() => project({ ...local, parentReference: { driveId: "b!other" } }), { message: "provider_error" });
  assert.throws(() => project({ ...local, remoteItem: { id: "x" } }), { message: "provider_error" });
  assert.throws(() => root.plan({ driveId: "s!1020101jlkjl12lx" }), { message: "invalid_arguments" });
});

test("a single item request is bound to the drive and the item it names", () => {
  const { url, project } = item.plan({ driveId: drive, driveItemId: "01ABCDEF" });
  assert.equal(url.pathname, "/v1.0/drives/" + drive + "/items/01ABCDEF");
  assert.equal(url.searchParams.has("$top"), false);
  const row = { id: "01ABCDEF", name: "book.xlsx", size: 4, parentReference: { driveId: drive }, remoteItem: null };
  assert.deepEqual(project(row), { id: "01ABCDEF", name: "book.xlsx", size: 4 });
  assert.throws(() => project({ ...row, id: "01OTHER" }), { message: "provider_error" });
  assert.throws(() => project({ ...row, parentReference: { driveId: "b!other" } }), { message: "provider_error" });
});

test("children are bound to the parent drive and parent item", () => {
  const { url, project } = children.plan({ driveId: drive, driveItemId: "01ABCDEF" });
  assert.equal(url.pathname, "/v1.0/drives/" + drive + "/items/01ABCDEF/children");
  const row = { id: "01CHILD", name: "a.xlsx", size: 3, parentReference: { driveId: drive, id: "01ABCDEF" }, remoteItem: null };
  assert.deepEqual(project(row), { id: "01CHILD", name: "a.xlsx", size: 3 });
  assert.throws(() => project({ ...row, parentReference: { driveId: drive, id: "01OTHER" } }), { message: "provider_error" });
});

test("versions are exported with a dotted version id leaf and the parent chain binding", () => {
  assert.equal(reads.includes(itemVersions), true);
  const version = itemVersions.plan({ driveId: drive, driveItemId: "01ABCDEF" });
  assert.equal(version.url.pathname, "/v1.0/drives/" + drive + "/items/01ABCDEF/versions");
  assert.deepEqual(version.project({ id: "2.0", size: 9 }), { id: "2.0", size: 9 });
  assert.equal(JSON.parse(itemVersions.transport.preconditions).produces.kind, "files.version");
  assert.throws(() => version.project({ id: "2.0.1", size: 9 }), { message: "provider_error" });
});
test("workbook evidence selects the hidden evidence fields without projecting them", () => {
  const { url, project } = root.plan({ driveId: drive });
  const select = url.searchParams.get("$select")?.split(",") ?? [];
  for (const name of ["id", "name", "file", "folder", "parentReference", "eTag"]) assert.ok(select.includes(name), name);
  const row = { id: "01ABC", name: "a.xlsx", size: 10, parentReference: { driveId: drive }, remoteItem: null, file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }, eTag: "\"{1},1\"" };
  assert.deepEqual(project(row), { id: "01ABC", name: "a.xlsx", size: 10 });
});
test("files.drives.list is the registered ownDrive producer on documented GET /me/drives", () => {
  assert.ok(list);
  assert.equal(list.operation.op, "files.drives.list");
  assert.deepEqual(list.right.scopes, ["Files.Read"]);
  assert.equal(list.transport.path, "/me/drives");
  assert.equal(list.transport.documentation, "drive-list");
  assert.equal(list.transport.projection, '{"id":"driveId","name":"string","driveType":"string"}');
  assert.equal(list.transport.preconditions, '{"produces":{"field":"id","kind":"files.drive"},"ownDrive":true}');
  assert.deepEqual(trustedReads([list]), [list.transport]);
  assert.throws(() => trustedReads([{ ...list }]), /untrusted read contract/);
});

test("Office text reads stay out of the shared array and are offline-only", () => {
  assert.equal(reads.includes(officeReads[0]!), false);
  assert.equal(officeReads.length, 3);
  assert.equal(trustedReads(officeReads).length, 3);
});

test("the redirect read is build-only evidence inside the shared evidence array", () => {
  assert.equal(buildOnlyReads.length, 1);
  assert.equal(reads.includes(buildOnlyReads[0]!), true);
  assert.equal(trustedReads(buildOnlyReads).length, 1);
});

test("the own business root read is pending and offline, with a protected root producer", () => {
  assert.equal(pendingRootReads.length, 1);
  assert.equal(reads.includes(pendingRootReads[0]!), false);
  assert.equal(pendingRootReads[0]!.operation.op, "files.drive.root.get");
  assert.equal(JSON.parse(pendingRootReads[0]!.transport.preconditions).produces.kind, "files.driveRoot");
});
