import assert from "node:assert/strict";
import test from "node:test";
import { defineRead } from "../../../packages/graph/src/contracts.ts";
import { libraryLookupSpecs, libraryRoleSpecs } from "../../../packages/graph/src/file-locations.ts";
import { ownerLookupSpecs, ownerRoleSpecs } from "../../../packages/graph/src/file-owner.ts";
import { selectorReads, roleReads, metricReads } from "../../../packages/graph/src/reads/file-selectors.ts";
import { evidenceReads, extraReads } from "../../../packages/graph/src/registry.ts";
import { metricProofs } from "./file-owner.proofs.ts";
import { selectorProofs } from "./file-selectors.proofs.ts";

test("each default lookup has a pinned parent, a stable comparison and no release or downstream authority", () => {
  assert.equal(selectorProofs.length, 34);
  for (const spec of [...ownerLookupSpecs(), ...libraryLookupSpecs()]) {
    const read = selectorReads.find(r => r.right.id === spec.op);
    assert(read && evidenceReads.includes(read) && !extraReads.includes(read));
    const { transport } = read;
    assert.deepEqual(JSON.parse(transport.projection), { name: "string", size: "number" });
    const p = JSON.parse(transport.preconditions);
    assert.equal(p.produces, undefined);
    assert.deepEqual(p.consumes.driveId.from, spec.target === "sites" ? ["files.sharepoint.default"] :
      spec.target === "groups" ? ["files.shared.library"] : ["files.drives.list"]);
    assert.equal((p.ownerFile?.helper ?? p.libraryHistory).authority, spec.op);
    if (p.ownerFile) assert.deepEqual(p.consumes.rootId.from, ["files.drive.root.get"]);
    for (const version of ["beta", "v1.0"]) {
      const proof = selectorProofs.find(r => r.sourceId === spec.operationId.replace(/^beta/, version));
      assert(proof && proof.kind === (version === "beta" ? "omission" : "alternate"));
      assert.equal(proof.authority, spec.op);
      assert.equal(proof.scope, "Files.Read");
      assert.equal(proof.preconditions, transport.preconditions);
    }
    const label = read.operation.label;
    const example = Object.fromEntries(Object.keys(spec.args ?? {}).map(key => [key,
      ({ driveId: "b!drive", rootId: "root", siteId: "example.sharepoint.com," + crypto.randomUUID() + "," + crypto.randomUUID(),
        groupId: crypto.randomUUID(), name: "Plan.txt", q: "Report" } as Record<string, string>)[key]]));
    const base = { ...spec, source: "Files", description: label.en, label, terms: "files", example };
    assert.doesNotThrow(() => defineRead(base));
    for (const patch of [{ scope: "Files.Read.All" }, { path: spec.path + "/content" }, { consumes: {} },
      { fields: { webUrl: "string" } as const }, { produces: { kind: "files.driveItem", field: "id" } }]) {
      assert.throws(() => defineRead({ ...base, ...patch }));
    }
  }
});

test("each file permission list and point binds to one item and excludes all principal and link properties", () => {
  assert.equal(roleReads.length, 9);
  for (const spec of [...ownerRoleSpecs(), ...libraryRoleSpecs()]) {
    const read = roleReads.find(r => r.right.id === spec.op);
    assert(read && evidenceReads.includes(read) && !extraReads.includes(read));
    assert.deepEqual(JSON.parse(read.transport.projection), { id: "id", roles: ["string"] });
    const p = JSON.parse(read.transport.preconditions);
    const point = spec.paging === "single";
    const issuer = point ? roleReads.find(r => r.right.id === p.consumes.permissionId.from[0]) : read;
    assert(issuer);
    if (spec.target === "drives") assert.equal(issuer.right.id, "files.owner.me.roles");
    else assert.equal(issuer.transport.path + (point ? "/{permission-id}" : ""), read.transport.path);
    if (point) assert.deepEqual(p.consumes.permissionId.parents, Object.keys(issuer.references?.consumes ?? {}));
    const label = read.operation.label;
    const example = Object.fromEntries(Object.keys(spec.args ?? {}).map(key => [key,
      ({ driveId: "b!drive", driveItemId: "File", permissionId: "1", groupId: crypto.randomUUID(),
        siteId: "example.sharepoint.com," + crypto.randomUUID() + "," + crypto.randomUUID() } as Record<string, string>)[key]]));
    const base = { ...spec, source: "Files", description: label.en, label, terms: "files", example };
    assert.doesNotThrow(() => defineRead(base));
    for (const patch of [{ fields: { shareId: "string" } as const }, { skipSelect: true as const },
      { scope: "Files.ReadWrite" }, { consumes: {} }]) {
      assert.throws(() => defineRead({ ...base, ...patch }));
    }
  }
});

test("each file metric has an independent clock or window, with no release or follow-up authority", () => {
  assert.equal(metricProofs.length, 7);
  assert.equal(metricReads.length, 7);
  for (const read of metricReads) {
    assert(evidenceReads.includes(read) && !extraReads.includes(read));
    const t = read.transport;
    const proof = metricProofs.find(p => p.kind !== "excluded" && p.authority === read.right.id);
    assert(proof && (proof.kind === "selected" || proof.kind === "omission"));
    assert.equal(proof.version, t.version);
    assert.equal(proof.preconditions, t.preconditions);
    assert.equal(t.scope, "Files.Read");
    const p = JSON.parse(proof.preconditions);
    assert.deepEqual(p.consumes.driveId.from, ["files.drives.list"]);
    assert.equal(p.produces, undefined);
    assert.equal(p.ownerFile.metric, t.path.includes("/items/") ? "file" : "drive");
    if (p.ownerFile.metric === "file") {
      assert.deepEqual(p.consumes.driveItemId.parents, ["driveId"]);
      assert.equal(p.ownerFile.helper.authority, read.right.id);
      assert.equal(p.ownerFile.helper.operationId, "drives.GetItems");
    } else assert.equal(p.ownerFile.helper, undefined);
  }
});
