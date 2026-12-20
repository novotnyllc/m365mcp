// Build-only rehearsal. The caller has verified both OpenAPI and CSDL models.
// No evidence or runtime registry is changed by this comparison.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence } from "./families.ts";
import { driveAction, verifyDriveDocumentation } from "./provenance-drive-calculators.ts";
import { driveClaim, drivePage } from "./resolution-drive-calculators.ts";
import { resolveSources, trustedReads, verifyPrerequisites } from "./resolution.ts";

export function replayDriveCalculators(candidates: readonly unknown[], file: (name: string) => string,
  evidence: Evidence, groups: Parameters<typeof resolveSources>[0], transports: Parameters<typeof resolveSources>[2],
  proofs: Parameters<typeof resolveSources>[3], decisions: ReturnType<typeof resolveSources>) {
  const { functionNames, pageScopes } = evidence;
  assert(functionNames?.size === 232);
  verifyDriveDocumentation(file, pageScopes);
  const pending = decisions.filter(d => d.sourceId.startsWith("v1.0:" + driveAction) || d.sourceId.startsWith("beta:" + driveAction));
  assert(pending.length === 732 && pending.every(d => d.kind === "pending"), "review previously pending workbook actions");
  const original = pending.map(row => row.sourceId).sort();
  assert.equal(createHash("sha256").update(JSON.stringify(original)).digest("hex"),
    "1b49047d452977b6d0e61b33e2908c5426b0010631379e8584bd8df161604b10", "review the original drive action set");
  const direct = trustedReads(candidates);
  assert(direct.length === 231 && direct.every(t => t.id !== "excel.drive.functions.days360"),
    "review the held calculator subset");
  const sources = new Map(evidence.sources.map(s => [s.id, s]));
  const links = direct.map(t => driveClaim(t, sources.get("v1.0:" + t.operationId), functionNames));
  const enriched = new Map(links.map(link => [link.source.id, link.source]));
  assert.equal(enriched.size, direct.length);
  const held = [...transports, ...direct];
  verifyPrerequisites(held);
  const pages = new Map(pageScopes);
  for (const row of enriched.values()) pages.set(drivePage(row.id), row.scopes);
  const claims = new Map(proofs);
  claims.set("Excel", [...(proofs.get("Excel") ?? []), ...links.map(link => link.proof)]);
  const detached = groups.map(group => ({ ...group, members: group.members.map(member => ({
    ...member, source: enriched.get(member.source.id) ?? member.source,
  })) }));
  const result = resolveSources(detached, pages, held, claims, evidence.auxiliary);
  const bySource = new Map(result.map(r => [r.sourceId, r]));
  for (const { proof } of links) {
    const row = bySource.get(proof.sourceId);
    assert(row?.kind === "selected" && row.transportId === proof.transportId && row.preflights?.length === 3);
  }
  for (const row of pending) if (!enriched.has(row.sourceId)) assert.equal(bySource.get(row.sourceId)?.kind, "pending");
  const ids = [...enriched.keys()].sort();
  return { signaturesPerVersion: 366, scalarSignatures: functionNames.size, registered: 0, heldStable: ids.length, stableWithoutCandidate: 366 - ids.length, betaPending: 366,
    sourceDigest: createHash("sha256").update(JSON.stringify(ids)).digest("hex"),
    evidence: ["v1.0:resources/excel.md", "v1.0:resources/workbook.md", "v1.0:resources/driveitem.md",
      "v1.0:api/driveitem-get.md", "v1.0:api/workbook-createsession.md", "v1.0:api/workbook-closesession.md",
      "concepts/excel-use-functions.md", "concepts/workbook-best-practice.md"],
    reason: "v1.0 supplied drive and item only. Signature parity alone does not establish beta session authorization." };
}
