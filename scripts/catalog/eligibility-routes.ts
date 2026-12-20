import assert from "node:assert/strict";
import { createHash } from "node:crypto";

// The CLI locks the complete source inventory. Independently lock which typed
// routes this rule may match, even when only a subset is still pending.
export function verifyRoutes(routes: Map<string, string>, digest: string) {
  const entries = Array.from(routes, ([key, owner]) => key + " " + owner).sort();
  assert.equal(createHash("sha256").update(entries.join("\n")).digest("hex"), digest, "review eligibility route changes");
}
