import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { selectorReads } from "../../../packages/graph/src/reads/file-selectors.ts";
import type { Resolution } from "../resolution.ts";

// Include the complete query shape, input types, hidden fields, issuer,
// owner/root checks and any membership probe for both documentation pins.
const wires = selectorReads.map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(wires)).digest("hex"),
  "e13b44367a89f64d2ff2fd9d1e4eb56fbcd5fa7ad13d10ae0bfce75e69f1ac67", "review file selectors");
export const ownSelectors = wires.filter(w => w.target === "me" || w.target === "users");
export const librarySelectors = wires.filter(w => w.target === "groups" || w.target === "sites");

export const selectorProofs: readonly Resolution[] = wires.flatMap((wire): Resolution[] => {
  const row = { ...wire, path: wire.path.replace(/\{[\w-]+\}/g, "{}"), sourceId: wire.operationId, transportId: wire.id };
  return [{ ...row, kind: "omission",
    reason: "Match the selected default drive and verified root or library before and after the lookup. Return names and sizes only." },
  { ...row, kind: "alternate", version: "v1.0", sourceId: row.sourceId.replace(/^beta:/, "v1.0:"),
    reason: "Both versions document the same Files.Read selector, output and query support. Only the beta route is used." }];
});
