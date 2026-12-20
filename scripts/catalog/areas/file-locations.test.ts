import assert from "node:assert/strict";
import test from "node:test";
import { locationReads } from "../../../packages/graph/src/reads/file-locations.ts";
import { trustedReads, type Resolution } from "../resolution.ts";
import { libraryRoot } from "../resolution-libraries.ts";
import { resolutions } from "./files.ts";

test("Files metadata has four exact library producers and three distinct root authorizations", () => {
  const transports = trustedReads(locationReads);
  const primary = resolutions.find(p => p.sourceId === libraryRoot);
  assert.ok(primary?.kind === "omission" && primary.transportId === "files.drive.root.children.list");
  assert.deepEqual(primary.siblings?.map(s => s.transportId), ["files.teams.root", "files.shared.root", "files.sharepoint.root"]);
  assert.equal(transports.length, 7);
  for (const transport of transports) {
    const root = transport.target === "drives";
    const proofs: readonly Resolution[] | undefined = root ? primary.siblings : resolutions;
    const match: Resolution | undefined = proofs?.find(p => p.kind !== "excluded" && p.transportId === transport.id &&
      p.kind === (root ? "omission" : "selected"));
    assert.ok(match && match.kind !== "excluded");
    assert.equal(match.sourceId, root ? libraryRoot : "beta:" + transport.operationId);
    for (const key of ["authority", "target", "effect", "method", "version", "scope", "documentation",
      "projection", "paging", "preconditions"] as const) assert.equal(match[key], transport[key]);
    assert.equal(match.path, root ? "/drives/{}/root/children" : transport.path);
    if (!root) assert.ok(resolutions.some(p => p.kind === "alternate" && p.sourceId === "v1.0:" + transport.operationId &&
      p.transportId === transport.id && p.preconditions === match.preconditions));
  }
});

test("both retired sharedWithMe sources stay excluded with explicit evidence", () => {
  for (const version of ["v1.0", "beta"]) {
    const proof = resolutions.find(p => p.sourceId === version + ":api/drive-sharedwithme.md#GET /me/drive/sharedWithMe");
    assert.ok(proof?.kind === "excluded");
    assert.equal(proof.evidence, "drive-sharedwithme");
    assert.match(proof.reason, /after November 2026/);
  }
});
