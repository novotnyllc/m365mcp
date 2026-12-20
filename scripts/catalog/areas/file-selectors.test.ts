import assert from "node:assert/strict";
import test from "node:test";
import { defineRead } from "../../../packages/graph/src/contracts.ts";
import { libraryLookupSpecs } from "../../../packages/graph/src/file-locations.ts";
import { ownerLookupSpecs } from "../../../packages/graph/src/file-owner.ts";
import { selectorReads } from "../../../packages/graph/src/reads/file-selectors.ts";
import { evidenceReads, extraReads } from "../../../packages/graph/src/registry.ts";
import { selectorProofs } from "./file-selectors.proofs.ts";

test("each default lookup has a pinned parent, a stable comparison and no release or downstream authority", () => {
  assert.equal(selectorProofs.length, 16);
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
