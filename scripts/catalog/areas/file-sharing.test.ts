import assert from "node:assert/strict";
import test from "node:test";
import { sharingReads } from "../../../packages/graph/src/reads/file-sharing.ts";
import { listDrives, rootChildren, itemChildren, itemGet, rootByName, driveRootGet } from "../../../packages/graph/src/reads/files.ts";
import { classify, type Source } from "../families.ts";
import { resolveSources, trustedReads, verifyPrerequisites, type Resolution } from "../resolution.ts";
import { sharingAlternate, sharingRoles, sharingStatus } from "./file-sharing.proofs.ts";
import { area, resolutions } from "./files.ts";

const routes = trustedReads([itemGet, ...sharingReads]);
const primary = resolutions.find(proof => proof.sourceId === sharingStatus.sourceId);
assert(primary && primary.kind === "selected");
const proofs: Exclude<Resolution, { kind: "excluded" }>[] = [{ ...primary, siblings: [sharingStatus] }, sharingRoles, sharingAlternate];
const pages = new Map(proofs.map(p => [p.version + ":api/" + p.documentation + ".md", ["Files.Read"]]));
const groups = proofs.map(proof => {
  const source: Source = { kind: "operation", id: proof.sourceId, version: proof.version, topic: "Files", subgroup: "drives",
    method: "GET", path: proof.path, operationId: proof.sourceId.split(":")[1]!, documentation: [proof.documentation],
    scopes: ["Files.Read"], body: false, parameters: ["drive-id", "driveItem-id", "$select"], grouped: [], selector: "drives", unusual: false };
  const family = classify(area, source);
  assert(family && family.effect === "read");
  return { topic: "Files", status: "review" as const, task: family.task, target: family.target, effect: family.effect,
    members: [{ source, rule: "fixture", reason: family.reason, evidence: undefined }] };
});
function resolve(entries = proofs, transports = routes, scopes = pages) {
  return resolveSources(groups, scopes, transports, new Map([["Files", entries]]));
}

test("owner item sharing proofs require separate reads, a current item probe and exact scope in each version", () => {
  assert.ok(primary.siblings?.includes(sharingStatus));
  assert.ok(resolutions.includes(sharingRoles) && resolutions.includes(sharingAlternate));
  const decisions = resolve();
  assert.deepEqual(decisions.map(d => d.kind), ["selected", "selected", "alternate"]);
  assert.deepEqual(decisions[0]?.siblings, [sharingStatus.transportId]);
  assert.deepEqual(decisions[1]?.preflights, [sharingStatus.sourceId]);
  const all = trustedReads([listDrives, rootChildren, itemChildren, driveRootGet, rootByName, itemGet, ...sharingReads]);
  verifyPrerequisites(all);
  assert.throws(() => verifyPrerequisites(all.filter(t => t.id !== sharingStatus.transportId)));
  for (const key of pages.keys()) assert.throws(() => resolve(proofs, routes, new Map(pages).set(key, ["Files.Read.All"])));
  assert.throws(() => resolve(proofs, routes.filter(t => t.id !== sharingStatus.transportId)));
  for (const patch of [{ scope: "Files.Read.All" }, { authority: "files.drive.item.get" }, { projection: '{"link":"string"}' },
    { preconditions: "{}" }]) {
    assert.throws(() => resolve([{ ...primary, siblings: [{ ...sharingStatus, ...patch }] }, sharingRoles, sharingAlternate]));
    assert.throws(() => resolve(proofs, routes.map(t => t.id === sharingRoles.transportId ? { ...t, ...patch } : t)));
  }
});
