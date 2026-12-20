import assert from "node:assert/strict";
import test from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { reads } from "../../src/reads/files.ts";

function producer() {
  const read = reads[0];
  assert.ok(read);
  return read;
}
const list = producer();
const oid = "11111111-2222-4333-8444-555555555555";
const owned = { id: "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z", name: "OneDrive", driveType: "personal", owner: { user: { id: oid } } };

test("files.drives.list is the registered ownDrive producer on documented GET /me/drives", () => {
  assert.equal(reads.length, 1);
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

test("the request selects owner and driveType for the check and only projected fields for output", () => {
  const { url, project } = list.plan({}, { oid });
  assert.equal(url.pathname, "/v1.0/me/drives");
  assert.equal(url.searchParams.get("$top"), "5");
  const select = url.searchParams.get("$select")?.split(",") ?? [];
  for (const name of ["id", "name", "driveType", "owner"]) assert.ok(select.includes(name), name);
  assert.deepEqual(project(owned), { id: owned.id, name: "OneDrive", driveType: "personal" });
});

test("drives owned by another identity, other drive types, and raw extra fields are rejected", () => {
  const { project } = list.plan({}, { oid });
  assert.throws(() => project({ ...owned, owner: { user: { id: "99999999-0000-4000-8000-000000000000" } } }), { message: "provider_error" });
  assert.throws(() => project({ ...owned, driveType: "documentLibrary" }), { message: "provider_error" });
  assert.equal("webUrl" in project({ ...owned, webUrl: "https://example.test/x" }), false);
  assert.throws(() => project({ ...owned, id: "s!1020101jlkjl12lx" }), { message: "provider_error" });
  assert.throws(() => list.plan({ limit: 20 }, { oid }));
});
