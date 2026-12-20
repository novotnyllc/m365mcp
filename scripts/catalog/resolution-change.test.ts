import assert from "node:assert/strict";
import test from "node:test";
import { defineChange } from "../../packages/graph/src/change.ts";
import { area } from "./areas/tasks.ts";
import { families, type Source } from "./families.ts";
import { resolveSources, trustedChanges, verifyCoverage, type PreflightProof, type Resolution } from "./resolution.ts";

const path = "/planner/tasks/{plannerTask-id}";
const entry = defineChange({
  op: "tasks.rename", source: "Planner", topic: "tasks.planner", terms: "rename",
  label: { en: "Rename", es: "Renombrar", ja: "名前の変更" }, description: "Rename a task.",
  revision: "1", scope: "Tasks.ReadWrite", target: "planner", version: "v1.0", path,
  guidance: { consequence: "Visible to the plan.", reconcile: "Check Planner.", changed: "Review again." },
  operationId: "planner.UpdateTasks", documentation: "plannertask-update",
  ids: { "plannerTask-id": "task" }, consumes: { task: { kind: "task", from: ["tasks.assigned"], global: true } },
  preflight: { path, operationId: "planner.GetTasks", documentation: "plannertask-get", display: "title" },
  method: "PATCH", status: 204, fields: ["title"], guard: "etag", example: { task: "abc", title: "New" },
});
const [read] = entry.preflights;
assert(read);
const update: Source = {
  id: "v1.0:planner.UpdateTasks", kind: "operation", operationId: "planner.UpdateTasks", version: "v1.0",
  topic: "Tasks", subgroup: "planner", method: "PATCH", path, selector: "planner",
  documentation: ["plannertask-update"], scopes: ["Tasks.ReadWrite"], grouped: [], parameters: [], body: true, unusual: false,
};
const get: Source = { ...update, id: "v1.0:planner.GetTasks", operationId: "planner.GetTasks", method: "GET",
  documentation: ["plannertask-get"], body: false };
const pages = new Map([
  ["v1.0:api/plannertask-get.md", ["Tasks.ReadWrite"]], ["v1.0:api/plannertask-update.md", ["Tasks.ReadWrite"]],
]);
const preflight: PreflightProof = {
  ...read, sourceId: get.id, transportId: "tasks.rename.preflight", consumer: "planner.UpdateTasks",
  reason: "Read current title and etag before editing",
};
const proof: Resolution = {
  ...entry.transport, kind: "selected", sourceId: update.id, transportId: "tasks.rename", reason: "Rename only",
  familyEffect: "edit, complete, move or reassign", preflights: [preflight],
};
function resolve(selection: Resolution, rows = [update, get], scopes = pages) {
  const groups = families([{ ...area, rules: area.rules.filter(rule => rule.id === "planner") }], rows);
  return resolveSources(groups, scopes, trustedChanges([entry], []), new Map([["Tasks", [selection]]]));
}

test("only compiled changes with distinct rights and preflight identities can enter the catalog", () => {
  assert.throws(() => trustedChanges([{ ...entry }], []), /untrusted/);
  assert.throws(() => trustedChanges([entry, entry], []), /duplicate/);
  assert.throws(() => trustedChanges([entry], [entry.transport]), /duplicate/);
  assert.throws(() => trustedChanges([entry], entry.preflights), /duplicate/);
});

test("a verified preflight does not resolve or expose an independent read", () => {
  const result = resolve(proof);
  assert.deepEqual(result.map(r => r.kind), ["selected", "pending"]);
  assert.deepEqual(result[0]?.preflights, [get.id]);
  assert.throws(() => verifyCoverage(result), /1 pending/);
  assert.throws(() => resolve(proof, [update]), /preflight source/);
  assert.throws(() => resolve(proof, [update, get], new Map([...pages].slice(1))), /scope/);
});

test("change and preflight must each prove the exact operation, effect, identity, target and delegated evidence", () => {
  for (const mismatch of [
    { sourceId: update.id }, { consumer: get.id }, { authority: "other" }, { transportId: proof.transportId },
    { effect: "write" }, { scope: "Tasks.Read" }, { projection: "{}" }, { preconditions: "{}" },
    { version: "beta" as const }, { path: "/me/tasks" }, { paging: "page" }, { documentation: "plannertask-update" },
  ]) assert.throws(() => resolve({ ...proof, preflights: [{ ...preflight, ...mismatch }] }));
  for (const mismatch of [
    { preflights: [] }, { preflights: [preflight, preflight] }, { effect: "read" }, { familyEffect: "create" },
  ]) assert.throws(() => resolve({ ...proof, ...mismatch }));
});
