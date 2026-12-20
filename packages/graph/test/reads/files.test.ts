import assert from "node:assert/strict";
import test from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { reads } from "../../src/reads/files.ts";

function at(index: number) {
  const read = reads[index];
  assert.ok(read);
  return read;
}
const list = at(0);
const root = at(1);
const oid = "11111111-2222-4333-8444-555555555555";
const drive = "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z";
const owned = { id: drive, name: "OneDrive", driveType: "personal", owner: { user: { id: oid } } };

test("files.drives.list is the registered ownDrive producer on documented GET /me/drives", () => {
  assert.equal(reads.length, 2);
  assert.equal(list.operation.op, "files.drives.list");
  assert.deepEqual(list.right.scopes, ["Files.Read"]);
  assert.equal(list.transport.path, "/me/drives");
  assert.equal(list.transport.projection, '{"id":"driveId","name":"string","driveType":"string"}');
  assert.equal(list.transport.preconditions, '{"produces":{"field":"id","kind":"files.drive"},"ownDrive":true}');
});

test("the drive list request selects owner and driveType and projects only the fields it declares", () => {
  const { url, project } = list.plan({}, { oid });
  assert.equal(url.pathname, "/v1.0/me/drives");
  const select = url.searchParams.get("$select")?.split(",") ?? [];
  for (const name of ["id", "name", "driveType", "owner"]) assert.ok(select.includes(name), name);
  assert.deepEqual(project(owned), { id: drive, name: "OneDrive", driveType: "personal" });
  assert.equal("webUrl" in project({ ...owned, webUrl: "https://example.test/x" }), false);
  assert.throws(() => project({ ...owned, owner: { user: { id: "99999999-0000-4000-8000-000000000000" } } }), { message: "provider_error" });
  assert.throws(() => project({ ...owned, driveType: "documentLibrary" }), { message: "provider_error" });
  assert.throws(() => project({ ...owned, id: "s!1020101jlkjl12lx" }), { message: "provider_error" });
});

test("root children is documented under /drives/{drive-id}/root/children and is registered with its producer", () => {
  assert.equal(root.transport.path, "/drives/{drive-id}/root/children");
  assert.equal(root.transport.documentation, "driveitem-list-children");
  assert.equal(root.transport.projection, '{"id":"driveItemId","name":"string","size":"number"}');
  assert.equal(trustedReads([list, root]).length, 2);
});

test("root children binds the drive and rejects remote or foreign-drive rows", () => {
  const { url, project } = root.plan({ driveId: drive });
  assert.equal(url.pathname, "/v1.0/drives/" + drive + "/root/children");
  const select = url.searchParams.get("$select")?.split(",") ?? [];
  for (const name of ["parentReference", "remoteItem"]) assert.ok(select.includes(name), name);
  const local = { id: "01ABC", name: "a.xlsx", size: 10, parentReference: { driveId: drive }, remoteItem: null };
  assert.deepEqual(project(local), { id: "01ABC", name: "a.xlsx", size: 10 });
  assert.throws(() => project({ ...local, parentReference: { driveId: "b!other" } }), { message: "provider_error" });
  assert.throws(() => project({ ...local, remoteItem: { id: "x" } }), { message: "provider_error" });
  assert.throws(() => root.plan({ driveId: "s!1020101jlkjl12lx" }), { message: "invalid_arguments" });
  assert.throws(() => root.plan({ driveId: drive, extra: 1 }), { message: "invalid_arguments" });
});
