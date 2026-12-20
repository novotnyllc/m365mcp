// Build-only evidence. This import is deliberately outside both runtime and
// release registries. The caller verifies both CSDL and OpenAPI pins first.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { driveCalculations } from "../../packages/graph/src/reads/excel-drive-functions.ts";
import type { Evidence } from "./families.ts";
import { driveAction, verifyBetaCalculatorPages, verifyDriveDocumentation } from "./provenance-drive-calculators.ts";
import { driveClaim, drivePage } from "./resolution-drive-calculators.ts";
import { trustedReads, type resolveSources } from "./resolution.ts";

function digest(ids: string[]) {
  return createHash("sha256").update(JSON.stringify(ids.sort())).digest("hex");
}

export function calculatorEvidence(file: (name: string) => string, beta: (name: string) => string, evidence: Evidence) {
  const { functionNames, pageScopes } = evidence;
  assert(functionNames?.size === 232);
  verifyDriveDocumentation(file, pageScopes);
  verifyBetaCalculatorPages(beta, pageScopes);
  const original = evidence.sources.filter(s => s.kind === "operation" && s.operationId.startsWith(driveAction));
  assert.equal(digest(original.map(s => s.id)), "1b49047d452977b6d0e61b33e2908c5426b0010631379e8584bd8df161604b10");
  const direct = trustedReads(driveCalculations.map(defineRead));
  const sources = new Map(original.map(s => [s.id, s]));
  const pairs = direct.map(t => {
    const stable = driveClaim(t, sources.get("v1.0:" + t.operationId), functionNames);
    const alternate = driveClaim(t, sources.get("beta:" + t.operationId), functionNames, "beta");
    return { stable, alternate };
  });
  const sourceDigest = digest(pairs.map(p => p.stable.source.id));
  assert.equal(sourceDigest, "d5f9a57ef1f3564f3b0410dc4cf21144360c54e45ce0c7d13c4458b5fc35df36", "review calculator subset");
  const links = pairs.flatMap(({ stable, alternate }) => [stable, alternate]);
  for (const { source } of links) pageScopes.set(drivePage(source.id), source.scopes);
  return { direct, links, sourceDigest };
}

export function calculatorReport(evidence: ReturnType<typeof calculatorEvidence>, decisions: ReturnType<typeof resolveSources>) {
  const rows = decisions.filter(d => d.sourceId.startsWith("v1.0:" + driveAction) || d.sourceId.startsWith("beta:" + driveAction));
  const bySource = new Map(rows.map(r => [r.sourceId, r]));
  assert.equal(bySource.size, 732);
  for (const { proof } of evidence.links) {
    const row = bySource.get(proof.sourceId);
    assert(row?.kind === proof.kind && row.transportId === proof.transportId);
    assert.deepEqual(row.preflights, ["drives.GetItems", "drives.drive.items.driveItem.workbook.createSession",
      "drives.drive.items.driveItem.workbook.closeSession"].map(id => proof.version + ":" + id));
    bySource.delete(proof.sourceId);
  }
  assert([...bySource.values()].every(row => row.kind === "pending"), "review remaining workbook actions");
  return { signaturesPerVersion: 366, selectedStable: evidence.direct.length, comparedBeta: evidence.direct.length,
    pending: bySource.size, sourceDigest: evidence.sourceDigest,
    reason: "Owned supplied-drive references only. Beta has the same scalar signature and session steps. Select v1.0 for equal fit. No release grants." };
}
