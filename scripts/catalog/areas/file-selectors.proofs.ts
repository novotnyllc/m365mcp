import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { roleReads, selectorReads } from "../../../packages/graph/src/reads/file-selectors.ts";
import type { Resolution } from "../resolution.ts";

// Include the complete query shape, input types, hidden fields, issuer,
// owner/root checks and any membership probe for both documentation pins.
const wires = [...selectorReads, ...roleReads].map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(wires)).digest("hex"),
  "a8af024040b98295ef4f29142585d139319ef0644afd108d90a29518d8b2e21e", "review file selectors");
export const ownSelectors = wires.filter(w => ["me", "users", "drives"].includes(w.target));
export const librarySelectors = wires.filter(w => w.target === "groups" || w.target === "sites");

export const selectorProofs: readonly Resolution[] = wires.flatMap((wire): Resolution[] => {
  const documented = wire.operationId.startsWith("beta:");
  const row = { ...wire, path: documented ? wire.path.replace(/\{[\w-]+\}/g, "{}") : wire.path,
    sourceId: documented ? wire.operationId : "beta:" + wire.operationId, transportId: wire.id };
  return [{ ...row, kind: documented ? "omission" : "selected",
    reason: wire.path.includes("/permissions") ? "Corroborate the same file on both sides. Select only permission ID and roles, returning sealed references." :
      "Match the selected default drive and verified root or library before and after the lookup. Return names and sizes only." },
  { ...row, kind: "alternate", version: "v1.0", sourceId: row.sourceId.replace(/^beta:/, "v1.0:"),
    reason: "Both versions document the same Files.Read selector, output and query support. Only the beta route is used." }];
});
