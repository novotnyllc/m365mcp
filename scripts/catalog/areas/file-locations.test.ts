import assert from "node:assert/strict";
import test from "node:test";
import { defaultItemReads, libraryHistoryReads, locationReads, navigationReads } from "../../../packages/graph/src/reads/file-locations.ts";
import { trustedReads, type Resolution } from "../resolution.ts";
import { libraryPair, libraryRoot } from "../resolution-libraries.ts";
import { resolutions } from "./files.ts";

test("Files metadata has four exact library producers and three distinct root authorizations", () => {
  const transports = trustedReads(locationReads);
  const primary = resolutions.find(p => p.sourceId === libraryRoot);
  assert.ok(primary?.kind === "omission" && primary.transportId === "files.drive.root.children.list");
  assert.deepEqual(primary.siblings?.filter(s => s.transportId.endsWith(".root")).map(s => s.transportId), ["files.teams.root", "files.shared.root", "files.sharepoint.root"]);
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

test("each library navigation sibling has its own authority and exact parent chain under a paired source", () => {
  for (const t of trustedReads(navigationReads)) {
    const sourceId = t.id.endsWith(".browse") ? libraryRoot : "v1.0:" + t.operationId;
    const primary = resolutions.find(p => p.sourceId === sourceId);
    assert.ok(primary && (primary.kind === "selected" || primary.kind === "omission"));
    const sibling = primary.siblings?.find(p => p.transportId === t.id);
    assert.ok(sibling);
    libraryPair(primary, sibling);
    for (const key of ["authority", "target", "effect", "method", "version", "scope", "documentation",
      "projection", "paging", "preconditions"] as const) assert.equal(sibling[key], t[key]);
    const alternate = resolutions.find(p => p.sourceId === sourceId.replace(/^v1[.]0:/, "beta:"));
    assert.ok(alternate?.kind === "alternate" && alternate.path === sibling.path &&
      alternate.scope === sibling.scope && alternate.transportId === primary.transportId && alternate.paging === sibling.paging);
    assert.throws(() => libraryPair(primary, { ...sibling, authority: primary.transportId }));
    assert.throws(() => libraryPair(primary, { ...sibling, sourceId: alternate.sourceId }));
    assert.throws(() => libraryPair(primary, { ...sibling, scope: "Files.Read.All" }));
    assert.throws(() => libraryPair(primary, { ...sibling, authority: "files.drive.item.get", transportId: "files.drive.item.get" }));
  }
});

test("held default-library reads have distinct omission and stable alternate evidence", () => {
  assert.equal(defaultItemReads.length, 4);
  for (const wire of trustedReads(defaultItemReads)) {
    const p = JSON.parse(wire.preconditions);
    const site = wire.target === "sites";
    assert.deepEqual(p.consumes.driveId.from, [site ? "files.sharepoint.default" : "files.shared.library"]);
    assert.deepEqual(p.consumes.driveItemId.parents, [site ? "siteId" : "groupId", "driveId"]);
    assert.equal(p.produces, undefined);
    for (const version of ["v1.0", "beta"]) {
      const proof = resolutions.find(r => r.sourceId === wire.operationId.replace(/^beta:/, version + ":"));
      assert.ok(proof && proof.kind === (version === "beta" ? "omission" : "alternate"));
      assert.equal(proof.transportId, wire.id);
      assert.equal(proof.path, wire.path.replace(/\{[\w-]+\}/g, "{}"));
      for (const key of ["authority", "target", "effect", "method", "scope", "documentation",
        "projection", "paging", "preconditions"] as const) assert.equal(proof[key], wire[key]);
    }
  }
});

test("library history binds all six metadata routes to a reviewed default drive or item corroboration", () => {
  assert.equal(libraryHistoryReads.length, 6);
  for (const wire of trustedReads(libraryHistoryReads)) {
    const p = JSON.parse(wire.preconditions);
    const h = p.libraryHistory;
    assert.equal(h.consumer, wire.operationId);
    assert.equal(h.authority, wire.id);
    const issuer = [...locationReads, ...defaultItemReads].find(r => r.transport.operationId === h.operationId);
    assert.ok(issuer && issuer.transport.scope === "Files.Read" && issuer.transport.path === h.path);
    assert.equal(h.delta, wire.id.endsWith(".delta"));
    for (const prefix of ["v1.0:", "beta:"]) {
      const proof = resolutions.find(r => r.sourceId === wire.operationId.replace(/^beta:/, prefix));
      assert.ok(proof && proof.kind === (prefix === "beta:" ? "omission" : "alternate"));
      assert.equal(proof.transportId, wire.id);
      assert.equal(proof.projection, wire.projection);
      assert.equal(proof.preconditions, wire.preconditions);
    }
  }
});
