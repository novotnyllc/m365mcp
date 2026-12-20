import assert from "node:assert/strict";
import { plannerChanges } from "../../packages/graph/src/changes/planner.ts";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const views = new Map([
  ["tasks.planner.moveInBucket", "BucketTaskBoardFormat"],
  ["tasks.planner.moveInProgress", "ProgressTaskBoardFormat"],
  ["tasks.planner.moveUnassigned", "AssignedToTaskBoardFormat"],
  ["tasks.planner.checkStep", "Details"],
]);

export function plannerProof(t: ChangeTransport): Action {
  const view = views.get(t.id);
  const contract = plannerChanges.find(entry => entry.right.id === t.id);
  assert(contract && view, "unreviewed Planner action");
  assert.deepEqual(t, { ...contract.transport, preflights: contract.preflights }, "Planner action or helper drift");
  const step = view === "Details";
  const parent = "/planner/tasks/{plannerTask-id}";
  const detail = parent + "/" + view.charAt(0).toLowerCase() + view.slice(1);
  const documentation = step ? "plannertaskdetails" : "planner" + view.toLowerCase().replace("boardformat", "boardtaskformat");
  const p = JSON.parse(t.preconditions);
  assert(t.version === "v1.0" && t.effect === "write" && t.method === "PATCH" && t.scope === "Tasks.ReadWrite" &&
    t.operationId === "planner.tasks.Update" + view && t.path === detail && t.documentation === documentation + "-update" &&
    t.preflights.length === (step ? 2 : 4) && t.id === "tasks.planner." + p.plannerAction &&
    p.guard === "etag" && p.prefer === "return=representation" && p.status === 200 && p.verifyAfter === true &&
    p.args.additionalProperties === false, "unverified Planner guard");
  const issuer = { kind: "tasks.planner.task", global: true,
    from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"] };
  assert.deepEqual(p.ids, { "plannerTask-id": "plannerTaskId" });
  assert.deepEqual(p.consumes, { plannerTaskId: issuer });
  assert.deepEqual(p.destination, step ? undefined : { anchorId: issuer });
  assert.deepEqual(p.fields, [step ? "isChecked" : "position"]);
  assert.deepEqual(p.args.required, step ? ["plannerTaskId", "stepTitle", "isChecked"] : ["plannerTaskId", "anchorId", "position"]);
  const checks = t.preflights.map((read, index) => {
    const task = index % 2 === 0;
    assert.deepEqual(JSON.parse(read.preconditions), {
      ids: { "plannerTask-id": index < 2 ? "plannerTaskId" : "anchorId" }, skipSelect: true,
    });
    assert(read.path === (task ? parent : detail) && read.scope === t.scope && read.authority === t.id &&
      (task || read.projection === t.projection), "unverified Planner task lookup");
    return { sourceId: task ? "v1.0:planner.GetTasks" : "v1.0:planner.tasks.Get" + view,
      documentation: task ? "plannertask-get" : documentation + "-get", scope: t.scope };
  });
  return { topic: "Tasks", effect: "update", sourceId: "v1.0:" + t.operationId, checks };
}
