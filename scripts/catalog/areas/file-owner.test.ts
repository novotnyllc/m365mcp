import assert from "node:assert/strict";
import test from "node:test";
import { ownerReads } from "../../../packages/graph/src/reads/file-owner.ts";
import { evidenceReads, extraReads } from "../../../packages/graph/src/registry.ts";
import type { Source } from "../families.ts";
import { trustedReads, verifyPrerequisites } from "../resolution.ts";
import { ownerEvidence, ownerProofs } from "./file-owner.proofs.ts";

function row(id: string, path: string, page: string): Source {
  const common = { id, path, method: "GET", version: id.split(":")[0]!, topic: "Files", subgroup: "drive", scopes: ["Files.Read"] };
  return id.includes(":api/") ?
    { ...common, kind: "documentation", documentation: page, request: "GET " + path } :
    { ...common, kind: "operation", operationId: id.split(":")[1]!, documentation: [page], grouped: [],
      selector: path.split("/")[1]!, body: false, unusual: false, parameters: [] };
}

test("owner evidence pins selectors and both metadata probes while redirect downloads remain held", () => {
  const registry = new Map(trustedReads(evidenceReads).map(t => [t.id, t]));
  verifyPrerequisites([...registry.values()]);
  const scopes = new Map([["v1.0:api/driveitem-get.md", ["Files.Read"]]]);
  const find = (id: string) => ({ group: { status: "review", effect: "read" }, source: row(id, id.includes(":api/") ?
    id.split("#GET ")[1]! : "/drives/{drive-id}/items/{driveItem-id}", "driveitem-get") });
  const primaries = ownerProofs.filter(proof => proof.kind !== "alternate");
  assert.equal(primaries.length, ownerReads.length);
  assert.equal(ownerProofs.length, 35);
  for (const read of ownerReads) {
    assert(evidenceReads.includes(read));
    assert.equal(extraReads.includes(read), !read.right.id.endsWith(".textDownload"));
    const t = read.transport;
    const proof = primaries.find(p => p.kind !== "excluded" && p.transportId === t.id);
    assert(proof && proof.kind !== "excluded");
    const source = row(proof.sourceId, proof.path, proof.documentation);
    const helpers = ownerEvidence(t, source, registry, find, scopes);
    for (const patch of [{ preconditions: "{}" }, { projection: '{"webUrl":"string"}' }, { scope: "Files.Read.All" },
      { target: "groups" }, { version: "v1.0" as const }]) {
      assert.throws(() => ownerEvidence({ ...t, ...patch }, source, registry, find, scopes));
    }
    if (helpers) {
      assert.deepEqual(helpers, [t.id.endsWith(".delta") ? "v1.0:api/driveitem-get.md#GET /me/drive/root" : t.target === "drives" ? "v1.0:drives.GetItems" :
        "v1.0:api/driveitem-get.md#GET " + (t.target === "me" ? "/me" : "/users/{}") + "/drive/items/{}"]);
      assert.throws(() => ownerEvidence(t, source, registry, () => undefined, scopes));
      assert.throws(() => ownerEvidence(t, source, registry, find, new Map()));
      const missing = new Map(registry);
      missing.delete(t.id.endsWith(".delta") ? "files.drive.root.get" : "files.drive.root.children.list");
      assert.throws(() => ownerEvidence(t, source, missing, find, scopes));
    }
  }
});
