import assert from "node:assert/strict";
import test from "node:test";
import { classify, type Source } from "../families.ts";
import { boardReads } from "../../../packages/graph/src/reads/planner-board.ts";
import { attachmentText, heldTaskReads, membershipPlans, plannerRequirements, personalActivity, reads } from "../../../packages/graph/src/reads/tasks.ts";
import { plannerChanges } from "../../../packages/graph/src/changes/planner.ts";
import { changes } from "../../../packages/graph/src/changes/tasks.ts";
import { trustedChanges, trustedReads } from "../resolution.ts";
import { actionProof } from "../resolution-actions.ts";
import { mediaEvidence } from "../resolution-media.ts";
import { area, resolutions } from "./tasks.ts";

function operation(path: string, method = "GET", version = "beta"): Source {
  return {
    kind: "operation", topic: "Tasks", version, method, path, subgroup: "tasks",
    id: "fixture", operationId: "fixture", documentation: [], scopes: [], selector: "", grouped: [],
    unusual: false, body: false, parameters: [],
  };
}

function decision(path: string, method = "GET", version = "beta") {
  const family = classify(area, operation(path, method, version));
  assert.ok(family, method + " " + path);
  assert.equal(family.status, "review");
  return family;
}

test("selectors retain the parent chain, including shared plans and channel variants", () => {
  const paths = [
    "/me", "/users/{user-id}", "/groups/{}", "/groups/{}/team/channels/{}", "/groups/{}/team/primaryChannel",
    "/teams/{}/channels/{}", "/teams/{}/primaryChannel",
    "/teamwork/teamTemplates/{}/definitions/{}/teamDefinition/channels/{}", "",
  ].map(root => root + "/planner/plans/{plan-id}/tasks");
  paths.push("/planner/tasks", "/me/planner/tasks", "/planner/buckets/{}/tasks", "/planner/plans/{}/buckets/{}/tasks",
    "/me/todo/lists/{}/tasks", "/users/{}/todo/lists/{}/tasks", "/planner/plans_v2/{}/tasks");
  assert.equal(new Set(paths.map(path => decision(path).target)).size, paths.length);
  assert.match(decision("/me/planner/plans").task, /shared/);
  assert.match(decision("/me/todo/lists").target, /sharing unresolved/);
});

test("My Day, history, goals, delta and comments answer separate questions", () => {
  const reads = ["/me/planner/myDayTasks", "/me/planner/tasks", "/planner/plans/{}/historyItems",
    "/planner/plans/{}/goals", "/planner/tasks/delta()", "/planner/tasks/{}/messages"];
  assert.equal(new Set(reads.map(path => decision(path).task)).size, reads.length);
  for (const path of reads) assert.equal(decision(path).effect, "read");
  const comments = "/planner/tasks/{}/messages";
  assert.equal(decision(comments, "POST").effect, "post");
  assert.equal(decision(comments + "/{}/setReaction", "POST").effect, "post reaction");
  assert.equal(decision(comments + "/{}/unsetReaction", "POST").effect, "remove reaction");
});

test("read hints cannot erase destructive, sharing, assignment or provisioning effects", () => {
  const provision = operation("/solutions/businessScenarios/{}/planner/getPlan", "POST");
  assert.equal(classify(area, { ...provision, scopes: ["BusinessScenarioData.Read.OwnedBy"] })?.effect, "create if absent");
  assert.match(decision("/me/todo/lists/{}", "DELETE").effect, /delete/);
  assert.match(decision("/planner/plans/{}/moveToContainer", "POST").effect, /access/);
  assert.match(decision("/planner/plans/{}/details", "PATCH").effect, /share/);
  assert.match(decision("/planner/tasks/{}", "PATCH").effect, /complete.*assign/);
  assert.equal(decision("/planner/tasks_v2/{}/userAssignments", "POST").effect, "assign");
  assert.match(decision("/planner/rosters/{}/members/{}", "DELETE").effect, /last-member/);
  assert.equal(decision("/me/todo/lists/{}/tasks/{}/attachments/{}/$value", "PUT").effect, "overwrite");
});

test("Basic and Unified plan limits and conflict evidence remain visible", () => {
  const basic = decision("/planner/plans/{}", "PATCH", "v1.0");
  assert.match(basic.reason ?? "", /Basic plans only/);
  assert.equal(basic.effect, "rename");
  assert.match(decision("/planner/plans/{}", "PATCH").effect, /label/);
  assert.match(decision("/planner/plans_v2/{}").reason ?? "", /premium/);
  const gap: Source = {
    kind: "documentation", topic: "Tasks", id: "fixture", subgroup: "tasks", version: "v1.0", scopes: ["Tasks.ReadWrite"],
    path: "/users/{}/todo/lists/{}/tasks", method: "PATCH", request: "PATCH /users/{}/todo/lists/{}/tasks",
    documentation: "todotasklist-update",
  };
  assert.equal(classify(area, gap)?.effect, "unresolved write");
  const old = { ...gap, version: "beta", method: "GET", path: "/me/tasks/lists", request: "GET /me/tasks/lists",
    documentation: "tasks-list-lists" };
  const retired = classify(area, old);
  assert.equal(retired?.status, "excluded");
  assert.match(retired.evidence, /tasks-overview/);
  assert.equal(classify(area, { ...old, version: "v1.0" }), undefined);
  assert.equal(classify(area, operation(old.path)), undefined);
});

test("unknown actions, parent navigation and methods do not inherit a family", () => {
  assert.equal(classify(area, operation("/planner/tasks/{}/notify", "POST")), undefined);
  assert.equal(classify(area, operation("/users/{}/unknown/planner/tasks")), undefined);
  assert.equal(classify(area, operation("/me/planner/myDayTasks", "POST")), undefined);
  assert.equal(classify(area, operation("/me/todo/lists/{}/tasks", "PATCH")), undefined);
  assert.equal(classify(area, operation("/planner/plans/{}/getUsageRights", "POST")), undefined);
});

test("To Do text proof binds the original delegated scope, path, projection and all parent references", () => {
  const [t] = trustedReads([attachmentText]);
  assert.ok(t);
  const fixture = operation(t.path, "GET", "v1.0");
  assert.equal(fixture.kind, "operation");
  const source = { ...fixture, selector: "me", id: "v1.0:" + t.operationId, operationId: t.operationId,
    documentation: [t.documentation], scopes: [t.scope], parameters: ["todoTaskList-id", "todoTask-id", "attachmentBase-id"] };
  const pages = new Map([["v1.0:api/taskfileattachment-get.md", ["Tasks.Read"]]]);
  const check = (transport = t, row = source, evidence = pages) =>
    mediaEvidence(transport, row, new Map(), () => undefined, evidence);
  check();
  assert.throws(() => check(t, source, new Map()));
  assert.throws(() => check(t, { ...source, selector: "users" }));
  assert.throws(() => check(t, { ...source, body: true }));
  assert.throws(() => check(t, { ...source, scopes: ["Tasks.ReadWrite"] }));
  assert.throws(() => check({ ...t, projection: JSON.stringify({ text: "string", webUrl: "string" }) }));
  assert.throws(() => check({ ...t, authority: "tasks.todo.attachments" }));
  assert.throws(() => check({ ...t, preconditions: t.preconditions.replace("todoText", "photo") }));
  assert.throws(() => check({ ...t, preconditions: t.preconditions.replace("tasks.todo.attachments", "tasks.todo.references") }));
});

test("Tasks evidence binds every read to one primary and keeps alternate versions within their original workload", () => {
  const transports = trustedReads([...reads, ...boardReads, ...heldTaskReads, attachmentText, plannerRequirements, personalActivity, membershipPlans]);
  assert.equal(new Set(resolutions.map(proof => proof.sourceId)).size, resolutions.length);
  assert.equal(resolutions.filter(proof => (proof.kind === "selected" || proof.kind === "omission") && proof.effect === "read").length, transports.length);
  for (const transport of transports) {
    const documented = transport.operationId.includes(":api/");
    const primary = resolutions.find(proof => proof.sourceId === (documented ? transport.operationId : transport.version + ":" + transport.operationId));
    assert.ok(primary && (primary.kind === "selected" || primary.kind === "omission"));
    assert.equal(primary.kind, documented ? "omission" : "selected");
    if (transport.id === "tasks.planner.assignedDelta") {
      assert.equal(primary.sourceId, "beta:api/plannertask-delta.md#GET /me/planner/tasks/delta");
      assert.equal(JSON.parse(primary.preconditions).deltaExpand, "details");
    }
    assert.equal(primary.transportId, transport.id);
    assert.equal(primary.authority, transport.id);
    assert.equal(primary.scope, ["tasks.todo.listDelta", "tasks.todo.self.listDelta"].includes(transport.id) ? "Tasks.ReadWrite" : "Tasks.Read");
    assert.equal(primary.method, "GET");
    assert.equal(primary.effect, "read");
    assert.equal(decision(primary.path, primary.method, primary.version).effect, "read");
    assert.equal(primary.transportId.split(".")[1], primary.path.includes("/todo/") ? "todo" : "planner");
    if (primary.version === "beta") {
      assert.ok(["plannergroup-list-plans", "planneruser-get", "plannerplan-delta", "planneruser-list-plans_v2", "planneruser-list-tasks_v2", "teamschannelplanner-list-plans", "plannergroup-list-plans_v2", "teamschannelplanner-list-plans_v2",
        "plan-get", "plan-list-buckets", "plan-list-tasks", "task-get", "planneruser-list-mydaytasks", "plannergoal-get", "plannerplan-list-goals", "plannerplan-list-historyitems",
        "plannerbucket-delta", "plannerplan-getusagerights", "plannertask-delta", "plannertask-get", "planneruser-list-favoriteplans", "planneruser-list-recentplans", "plannertask-list-messages", "plannertaskdetails-get",
        "planner-list-plans_v2", "planner-list-tasks_v2", "planneruser-list-rosterplans", "plannerroster-list-plans"].includes(primary.documentation));
    }
  }
  for (const proof of resolutions) {
    if (proof.kind === "selected" || proof.kind === "omission") continue;
    assert.equal(proof.kind, "alternate");
    if (proof.effect === "write") {
      const stable = changes.find(item => item.transport.id === proof.transportId);
      assert.ok(stable);
      assert.equal(proof.sourceId, "beta:" + stable.transport.operationId);
      assert.equal(stable.transport.version, "v1.0");
      assert.equal(proof.authority, stable.right.id);
      assert.equal(proof.path, stable.transport.path);
      assert.equal(proof.scope, "Tasks.ReadWrite");
      assert.equal(proof.familyEffect, decision(proof.path, proof.method, proof.version).effect);
      assert.equal(proof.preconditions, stable.transport.preconditions);
      assert.equal(proof.projection, stable.transport.projection);
      assert.equal(proof.preflights, undefined);
      assert.equal(stable.preflights.length, 1);
      continue;
    }
    const stable = transports.find(item => item.id === proof.transportId);
    assert.ok(stable);
    assert.equal(proof.sourceId, "beta:" + stable.operationId.replace(/^v1\.0:/, ""));
    assert.equal(stable.version, "v1.0");
    assert.equal(proof.path, stable.operationId.includes(":api/") ? stable.path.replace(/\{[\w-]+\}/g, "{}") : stable.path);
    assert.equal(proof.preconditions, stable.preconditions);
    assert.equal(proof.projection, stable.projection);
    assert.equal(proof.scope, stable.scope);
    assert.equal(proof.authority, stable.authority);
    assert.equal(proof.paging, stable.paging);
    assert.equal(proof.transportId.split(".")[1], proof.path.includes("/todo/") ? "todo" : "planner");
    assert.equal(proof.version, "beta");
  }
});

test("Planner equivalents preserve plan, bucket and task bindings without granting assignment access", () => {
  const planner = resolutions.flatMap(proof => proof.kind === "alternate" && proof.effect === "read" && proof.transportId.startsWith("tasks.planner.")
    ? [proof.transportId] : []);
  assert.deepEqual(planner.sort(), [
    "tasks.planner.assigned", "tasks.planner.assignmentOrder", "tasks.planner.bucket", "tasks.planner.bucketOrder", "tasks.planner.bucketTasks", "tasks.planner.buckets",
    "tasks.planner.bucketsByPlan", "tasks.planner.byOwner", "tasks.planner.labels", "tasks.planner.plan",
    "tasks.planner.planTasks", "tasks.planner.plans", "tasks.planner.progressOrder", "tasks.planner.self.assigned", "tasks.planner.self.plans", "tasks.planner.tasksByPlan",
  ]);
  const assignments = resolutions.find(proof => proof.sourceId === "beta:planner.GetTasks");
  assert.equal(assignments?.kind, "selected");
  assert.equal(assignments.transportId, "tasks.planner.assignments");
  assert.notEqual(assignments.authority, "tasks.planner.task");
});

test("each Tasks change proves its exact field authority and preflight separately", () => {
  const transports = trustedChanges([...changes, ...plannerChanges], trustedReads(reads));
  const proofs = resolutions.flatMap(proof => proof.kind === "selected" && proof.effect === "write"
    ? [proof, ...proof.siblings ?? []] : []);
  assert.equal(proofs.length, transports.length);
  for (const transport of transports) {
    const proof = proofs.find(item => item.transportId === transport.id);
    assert.ok(proof);
    const prefix = transport.id === "tasks.planner.postComment" ? "beta:" : "v1.0:";
    assert.equal(proof.sourceId, prefix + transport.operationId);
    assert.equal(proof.scope, "Tasks.ReadWrite");
    assert.equal(proof.authority, transport.id);
    assert.equal(proof.familyEffect, decision(transport.path, transport.method, transport.version).effect);
    if (transport.id === "tasks.todo.createList") {
      assert.deepEqual(proof.preflights, []);
      assert.equal(JSON.parse(proof.preconditions).guard, "create");
      assert.equal(proof.path, "/me/todo/lists");
      continue;
    }
    if (transport.id === "tasks.planner.addStep") {
      assert.deepEqual(proof.preflights?.map(p => p.sourceId), ["v1.0:planner.GetTasks", "v1.0:planner.tasks.GetDetails"]);
      const details = proof.preflights?.[1];
      assert.equal(details?.authority, proof.authority);
      assert.equal(details?.scope, proof.scope);
      assert.equal(details?.path, proof.path);
      assert.equal(details?.consumer, transport.operationId);
    }
    const [preflight] = proof.preflights ?? [];
    assert.ok(preflight);
    assert.equal(preflight.sourceId, prefix + transport.preflights[0]?.operationId);
    assert.equal(preflight.consumer, transport.operationId);
    assert.equal(preflight.authority, proof.authority);
    assert.equal(preflight.effect, "read");
    assert.equal(preflight.scope, proof.scope);
  }
});

test("only reviewed generated Planner mutations are candidates for read-only navigation exclusion", () => {
  function generated(path: string, method: string, operationId: string, version = "beta") {
    const source = operation(path, method, version);
    assert.equal(source.kind, "operation");
    return { ...source, id: version + ":" + operationId, operationId };
  }
  for (const source of [
    generated("/planner/tasks_v2/{task-id}/customFieldValues", "POST", "planner.tasks_v2.CreateCustomFieldValues"),
    generated("/planner/tasks_v2/{task-id}/customFieldValues/{customFieldValue-id}", "PATCH", "planner.tasks_v2.UpdateCustomFieldValues"),
    generated("/planner/tasks_v2/{task-id}/customFieldValues/{customFieldValue-id}", "DELETE", "planner.tasks_v2.DeleteCustomFieldValues"),
    generated("/planner/tasks_v2/{task-id}/messages", "POST", "planner.tasks_v2.CreateMessages"),
    generated("/planner/tasks_v2/{task-id}/messages/{plannerChatMessage-id}", "PATCH", "planner.tasks_v2.UpdateMessages"),
    generated("/planner/tasks_v2/{task-id}/messages/{plannerChatMessage-id}", "DELETE", "planner.tasks_v2.DeleteMessages"),
    generated("/planner/tasks/{plannerTask-id}/details", "DELETE", "planner.tasks.DeleteDetails", "v1.0"),
    generated("/planner/plans/{plannerPlan-id}/details", "DELETE", "planner.plans.DeleteDetails"),
    generated("/planner/tasks/{plannerTask-id}/bucketTaskBoardFormat", "DELETE", "planner.tasks.DeleteBucketTaskBoardFormat"),
    generated("/planner/plans/{plannerPlan-id}/historyItems", "POST", "planner.plans.CreateHistoryItems"),
    generated("/planner/plans/{plannerPlan-id}/historyItems/{plannerHistoryItem-id}", "PATCH", "planner.plans.UpdateHistoryItems"),
    generated("/planner/plans/{plannerPlan-id}/historyItems/{plannerHistoryItem-id}", "DELETE", "planner.plans.DeleteHistoryItems"),
  ]) {
    const result = classify(area, source);
    assert.equal(result?.status, "excluded");
    assert.match(result.reason, /read-only/);
    assert.match(result.evidence, /graph\/api\/resources\/(?:planner\w+|customfieldvalue).*#methods$/);
    assert.equal(classify(area, { ...source, scopes: ["Tasks.ReadWrite"] })?.status, "review");
    assert.equal(classify(area, { ...source, documentation: ["new-page"] })?.status, "review");
    assert.equal(classify(area, { ...source, operationId: "different" })?.status, "review");
  }
  assert.equal(classify(area, generated("/planner/tasks_v2/{task-id}/messages", "POST", "planner.tasks.CreateMessages"))?.status, "review");
  assert.equal(classify(area, generated("/planner/tasks_v2/{task-id}/checklist", "POST", "planner.tasks_v2.CreateChecklist"))?.status, "review");
  assert.equal(classify(area, generated("/planner/tasks_v2/{task-id}/messages", "GET", "planner.tasks_v2.ListMessages"))?.status, "review");
  assert.equal(decision("/planner/tasks/{}/details", "PATCH").status, "review");
  assert.equal(decision("/planner/tasks/{}/messages/{}", "DELETE").status, "review");
  assert.equal(decision("/planner/plans/{}/historyItems", "GET").status, "review");
});

test("Planner proof pins the details and both board lookups to independent reference inputs", () => {
  for (const t of trustedChanges(plannerChanges, trustedReads(reads))) {
    const p = JSON.parse(t.preconditions);
    const proof = actionProof(t);
    const step = t.id === "tasks.planner.checkStep";
    const lookup = "v1.0:" + t.operationId.replace(".Update", ".Get");
    const pair = ["v1.0:planner.GetTasks", lookup];
    assert.deepEqual(proof?.checks.map(c => c.sourceId),
      t.id === "tasks.planner.moveBucket" ? [lookup, lookup] : step ? pair : [...pair, ...pair]);
    assert.equal(proof?.sourceId, "v1.0:" + t.operationId);
    assert.throws(() => actionProof({ ...t, scope: "Group.ReadWrite.All" }));
    assert.throws(() => actionProof({ ...t, preflights: t.preflights.slice(0, -1) }));
    assert.throws(() => actionProof({ ...t, projection: "{}" }));
    for (const override of [{ guard: "reread" }, { fields: ["orderHint"] }, { verifyAfter: false },
      { status: 204 }, { consumes: {} }, { destination: {} }, { plannerAction: "deleteTask" }]) {
      assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...override }) }));
    }
  }
});
