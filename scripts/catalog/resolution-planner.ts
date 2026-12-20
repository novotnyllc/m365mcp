import assert from "node:assert/strict";
import { plannerChanges } from "../../packages/graph/src/changes/planner.ts";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const views = new Map([
  ["tasks.planner.moveBucket", "Buckets"],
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
  const column = view === "Buckets";
  const slot = column ? "plannerBucket-id" : "plannerTask-id";
  const key = column ? "plannerBucketId" : "plannerTaskId";
  const prefix = column ? "planner." : "planner.tasks.";
  const parent = "/planner/tasks/{plannerTask-id}";
  const detail = column ? "/planner/buckets/{plannerBucket-id}" : parent + "/" + view.charAt(0).toLowerCase() + view.slice(1);
  const documentation = column ? "plannerbucket" : step ? "plannertaskdetails" : "planner" + view.toLowerCase().replace("boardformat", "boardtaskformat");
  const p = JSON.parse(t.preconditions);
  assert(t.version === "v1.0" && t.effect === "write" && t.method === "PATCH" && t.scope === "Tasks.ReadWrite" &&
    t.operationId === prefix + "Update" + view && t.path === detail && t.documentation === documentation + "-update" &&
    t.preflights.length === (step || column ? 2 : 4) && t.id === "tasks.planner." + p.plannerAction &&
    p.guard === "etag" && p.prefer === "return=representation" && p.status === 200 && p.verifyAfter === true &&
    p.args.additionalProperties === false, "unverified Planner guard");
  const issuer = column ? { kind: "tasks.planner.bucket", global: true, from: ["tasks.planner.buckets"] } :
    { kind: "tasks.planner.task", global: true,
    from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"] };
  assert.deepEqual(p.ids, { [slot]: key });
  assert.deepEqual(p.consumes, { [key]: issuer });
  assert.deepEqual(p.destination, step ? undefined : { anchorId: issuer });
  assert.deepEqual(p.fields, [step ? "isChecked" : "position"]);
  assert.deepEqual(p.args.required, step ? ["plannerTaskId", "stepTitle", "isChecked"] : [key, "anchorId", "position"]);
  const checks = t.preflights.map((read, index) => {
    const task = !column && index % 2 === 0;
    assert.deepEqual(JSON.parse(read.preconditions), {
      ids: { [slot]: index < (column ? 1 : 2) ? key : "anchorId" }, skipSelect: true,
    });
    assert(read.path === (task ? parent : detail) && read.scope === t.scope && read.authority === t.id &&
      (task || read.projection === t.projection), "unverified Planner task lookup");
    return { sourceId: task ? "v1.0:planner.GetTasks" : "v1.0:" + prefix + "Get" + view,
      documentation: task ? "plannertask-get" : documentation + "-get", scope: t.scope };
  });
  return { topic: "Tasks", effect: "update", sourceId: "v1.0:" + t.operationId, checks };
}
