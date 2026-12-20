import assert from "node:assert/strict";
import test from "node:test";
import { boardReads } from "../../src/reads/planner-board.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";

test("held Planner board checks bind a Basic task and disclose no hints or identities", () => {
  const id = "T".repeat(28);
  for (const read of boardReads) {
    assert.ok(evidenceReads.includes(read) && !extraReads.includes(read));
    const { consumes, matchArgs } = JSON.parse(read.transport.preconditions);
    assert.deepEqual(matchArgs, { id: "plannerTaskId" });
    assert.deepEqual(consumes, { plannerTaskId: { global: true, kind: "tasks.planner.task",
      from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"] } });
    const step = read.plan({ plannerTaskId: id });
    assert.equal(step.url.href, "https://graph.microsoft.com/v1.0" + read.transport.path.replace("{plannerTask-id}", id));
    const assignment = read.right.id.endsWith(".assignmentOrder");
    const field = assignment ? "unassignedOrderHint" : "orderHint";
    const row = { id, [field]: "a0+", orderHintsByAssignee: { "00000000-0000-4000-8000-000000000001": "z" } };
    assert.deepEqual({ ...step.project(row) }, assignment ? { hasUnassignedOrder: true, assigneeOrderCount: 1 } : { hasOrder: true });
    assert.deepEqual({ ...step.project({ ...row, [field]: null }) },
      assignment ? { hasUnassignedOrder: false, assigneeOrderCount: 1 } : { hasOrder: false });
    assert.throws(() => step.project({ ...row, id: "A".repeat(28) }));
    assert.throws(() => step.project({ ...row, [field]: "bad\n" }));
    assert.throws(() => step.project({ ...row, [field]: undefined }));
    if (assignment) assert.throws(() => step.project({ ...row, orderHintsByAssignee: { raw: "a" } }));
  }
});
