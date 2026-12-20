import { driveCalculation, drivePage } from "./resolution-drive-calculators.ts";
import assert from "node:assert/strict";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { driveHelpers, driveWorkbookSpecs } from "../../packages/graph/src/workbook-drive.ts";
import type { Resolution, Transport } from "./resolution.ts";
import type { Source } from "./families.ts";

// Verify enrollment of the whole producer chain against exact held contracts.
// A partial set cannot replace or silently suppress its detached rehearsal.
export function enrolledDriveWorkbooks(transports: readonly Transport[], expected: readonly Transport[]) {
  const registered = transports.filter(t => t.id.startsWith("excel.drive."));
  if (!registered.length) return false;
  const ordered = (rows: readonly Transport[]) => rows.toSorted((a, b) => a.id.localeCompare(b.id));
  assert.deepEqual(ordered(registered), ordered(expected), "incomplete or changed workbook enrollment");
  return true;
}

// These claims require independently linked source rows and a complete Files issuer chain.
export function heldDriveWorkbooks() {
  const reads = driveWorkbookSpecs().map(defineRead);
  const resolutions: Resolution[] = reads.map(({ transport }) => ({
    ...transport, sourceId: "v1.0:" + transport.operationId, kind: "selected", transportId: transport.id,
    reason: "Same-page v1.0 SDK call by drive and item ID. Own business drive references, version-bound workbook, " +
      "one nonpersistent session and no continuation. Separate authority from default-drive operations.",
  }));
  return { reads, resolutions };
}

export function driveWorkbookProof(t: Transport,
  lookup: (id: string) => {source: Source; group: {status: string; effect: string}} | undefined,
  pages: ReadonlyMap<string, readonly string[]>, version: "v1.0" | "beta" = "v1.0") {
  const calculation = driveCalculation(t);
  if (!calculation) {
    assert.equal(version, "v1.0");
    const spec = driveWorkbookSpecs().find(entry => entry.op === t.id);
    assert(spec, "unreviewed workbook by drive");
    assert.deepEqual(t, defineRead(spec).transport, "changed drive workbook contract");
  }
  const helpers = driveHelpers(t.operationId, t.id);
  const steps = [t, ...helpers];
  const effects = [calculation ? "calculate" : "read", "read", "create session", "close session"];
  return steps.map((step, i) => {
    const key = version + ":" + step.operationId;
    const entry = lookup(key);
    const row = entry?.source;
    const primary = calculation && i === 0;
    const page = primary ? drivePage(key) : version + ":api/" + step.documentation + ".md";
    assert(entry && row?.kind === "operation" && row.version === version && row.id === key && row.operationId === step.operationId &&
      row.topic === (i === 1 ? "Files" : "Excel") && row.method === step.method && row.path === step.path &&
      entry.group.status === "review" && entry.group.effect === effects[i] &&
      row.documentation.includes(step.documentation) && row.scopes.includes(t.scope) && pages.get(page)?.includes(t.scope),
    "unproven drive workbook operation " + key);
    if (i !== 1) assert.deepEqual(pages.get(primary ? page : page + "#" + key), ["Files.ReadWrite"], "missing direct SDK proof");
    return key;
  }).slice(1);
}
