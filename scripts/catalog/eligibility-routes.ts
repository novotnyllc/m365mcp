import assert from "node:assert/strict";
import { createHash } from "node:crypto";

// The CLI locks the complete source inventory. Independently lock which typed
// routes this rule may match, even when only a subset is still pending.
export function verifyRoutes(routes: Map<string, string>, digest: string) {
  const entries = Array.from(routes, ([key, owner]) => key + " " + owner).sort();
  assert.equal(createHash("sha256").update(entries.join("\n")).digest("hex"), digest, "review eligibility route changes");
}

type Decision = { sourceId: string; kind: string; transportId?: string };

// A generated sibling can be excluded while the real user task is still
// pending. Once mapped, the task must point at an actual transport.
export function assertSurvivingTasks(decisions: readonly Decision[], keep: ReadonlyMap<string, readonly string[]>) {
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  for (const [id, tasks] of keep) {
    if (byId.get(id)?.kind !== "excluded") continue;
    for (const task of tasks) {
      const entry = byId.get(task);
      assert(entry && (entry.kind === "pending" || (entry.kind !== "excluded" && entry.transportId)),
        "missing user task " + task);
    }
  }
}
