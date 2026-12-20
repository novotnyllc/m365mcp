import assert from "node:assert/strict";
import test from "node:test";
import { defineChange } from "../../packages/graph/src/change.ts";
import { families, type Source } from "./families.ts";
import { actionProof } from "./resolution-actions.ts";
import { resolveSources, trustedChanges, verifyPrerequisites, type Resolution } from "./resolution.ts";

test("the documented sent-items omission requires both separately bound GETs in order", () => {
  const [entry] = trustedChanges([defineChange({ mailAction: "mail.recall" })], []);
  assert(entry);
  const request = "POST /me/mailFolders/sentitems/messages/{}/recall";
  const source: Source = {
    id: "beta:api/message-recall.md#" + request, kind: "documentation", version: "beta", topic: "Mail",
    subgroup: "messages", method: "POST", path: request.slice(5), documentation: "message-recall", request, scopes: ["Mail.ReadWrite"],
  };
  const lookups: Source[] = entry.preflights.map(t => ({
    id: "beta:" + t.operationId, kind: "operation", operationId: t.operationId, version: "beta", topic: "Mail",
    subgroup: "lookup", method: "GET", path: t.path, selector: "me", documentation: [t.documentation],
    grouped: [], unusual: false, body: false, parameters: [], scopes: [t.scope],
  }));
  const groups = families([{ topic: "Mail", rules: [{ id: "fixture", classify: s => ({
    task: "mail", target: "owner", effect: s.method === "GET" ? "read" : "recall",
  }) }] }], [source, ...lookups]);
  const pages = new Map([["beta:api/message-recall.md", ["Mail.ReadWrite"]],
    ["beta:api/message-get.md", ["Mail.Read"]], ["beta:api/mailfolder-get.md", ["Mail.ReadWrite"]]]);
  const checks = entry.preflights.map(t => ({ ...t, sourceId: "beta:" + t.operationId, transportId: t.id, reason: "Review target" }));
  const proof: Resolution = { ...entry, path: request.slice(5), sourceId: source.id, kind: "omission", familyEffect: "recall",
    transportId: entry.id, reason: "Sent items only", preflights: checks };
  const run = (r: Resolution) => resolveSources(groups, pages, [entry], new Map([["Mail", [r]]]));
  assert.deepEqual(run(proof).map(d => d.kind), ["omission", "pending", "pending"]);
  assert.throws(() => run({ ...proof, preflights: checks.slice(1) }), /preflight/);
  assert.throws(() => run({ ...proof, preflights: checks.toReversed() }), /preflight/);
  assert.throws(() => run({ ...proof, familyEffect: "write" }), /action/);
  assert.throws(() => run({ ...proof, preflights: checks.map(c => ({ ...c, consumer: "other" })) }), /preflight/);
});

test("unsubscribe binds the own-user selector, send and remove authority and single message", () => {
  const [entry] = trustedChanges([defineChange({ mailAction: "mail.unsubscribe" })], []);
  assert(entry);
  assert.equal(actionProof(entry)?.effect, "send and delete");
  for (const change of [{ ownOid: false }, { requiresRights: ["mail.read", "mail.send"] }, { body: {} }]) {
    assert.throws(() => actionProof({ ...entry, preconditions: JSON.stringify({ ...JSON.parse(entry.preconditions), ...change }) }));
  }
});

test("registry closure rejects missing rights, wrong issuer types and unseeded navigation cycles", () => {
  const [entry] = trustedChanges([defineChange({ mailAction: "mail.unsubscribe" })], []);
  assert(entry);
  const producer = { ...entry, id: "mail.messages.targets", preconditions: JSON.stringify({ produces: { kind: "mail.message" } }) };
  verifyPrerequisites([producer, entry]);
  assert.throws(() => verifyPrerequisites([entry]), /producer/);
  assert.throws(() => verifyPrerequisites([producer, { ...entry,
    preconditions: JSON.stringify({ requiresRights: ["mail.other"] }) }]), /unreachable/);
  function recursive(kind: string, from: string[]) {
    return { ...producer, id: "tree", preconditions: JSON.stringify({ produces: { kind }, consumes: { parent: { kind, from } } }) };
  }
  assert.throws(() => verifyPrerequisites([recursive("mail.message", ["tree"])]), /unreachable/);
  assert.throws(() => verifyPrerequisites([producer, recursive("mail.folder", ["tree", producer.id])]), /producer/);
  verifyPrerequisites([producer, recursive("mail.message", ["tree", producer.id])]);
});

test("task creation distinguishes a personal list from protected Planner parents and fixed bucket ordering", async () => {
  const { changes } = await import("../../packages/graph/src/changes/tasks.ts");
  const entries = trustedChanges(changes, []);
  for (const id of ["tasks.todo.createList", "tasks.planner.createTask", "tasks.planner.createBucket"]) {
    const t = entries.find(entry => entry.id === id);
    assert(t);
    const proof = actionProof(t);
    assert.equal(proof?.sourceId, "v1.0:" + t.operationId);
    assert.equal(proof?.checks.length, id === "tasks.todo.createList" ? 0 : 1);
    const p = JSON.parse(t.preconditions);
    for (const change of [{ fields: ["planId"] }, { fixed: { orderHint: "different" } },
      { consumes: { plannerPlanId: { kind: "tasks.planner.plan", from: ["other"] } } }]) {
      assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
    }
    if (t.preflights.length) {
      assert.throws(() => actionProof({ ...t, preflights: [] }));
      assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, planIdFrom: "userInput" }) }));
    }
  }
});

test("Inbox rules permit only false and require the current protected rule state", async () => {
  const { disableRule } = await import("../../packages/graph/src/changes/mail.ts");
  const [t] = trustedChanges([disableRule], []);
  assert(t);
  assert.equal(actionProof(t)?.checks[0]?.scope, "MailboxSettings.Read");
  const p = JSON.parse(t.preconditions);
  for (const change of [{ fields: ["conditions"] }, { consumes: {} }, { fixed: { isEnabled: true } },
    { ruleGuard: undefined }, { ruleGuard: { isReadOnly: true, hasError: false } }, { ruleGuard: { isReadOnly: false, hasError: true } },
    { args: { ...p.args, properties: { ...p.args.properties, isEnabled: { type: "boolean", const: true } } } }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, preflights: [] }));
});

test("one Planner checklist addition requires task identity, details ETag and a fresh unchecked key", async () => {
  const { bindings } = await import("../../packages/graph/src/reads/tasks.ts");
  const [t] = trustedChanges([defineChange({ ...bindings.inPlannerTask, op: "tasks.planner.addStep", source: "Planner",
    topic: "tasks.planner", label: { en: "Add", es: "Añadir", ja: "追加" }, description: "Add one step.", terms: "step",
    revision: "1", scope: "Tasks.ReadWrite", target: "planner", version: "v1.0", path: "/planner/tasks/{plannerTask-id}/details",
    method: "PATCH", operationId: "planner.tasks.UpdateDetails", documentation: "plannertaskdetails-update",
    fields: ["title"], guard: "etag", status: 204, example: { ...bindings.inPlannerTask.example, title: "Review" },
    guidance: { consequence: "Add one step.", changed: "Check again.", reconcile: "Check Planner." },
    preflight: { path: "/planner/tasks/{plannerTask-id}", operationId: "planner.GetTasks", documentation: "plannertask-get", display: "title" },
  })], []);
  assert(t);
  assert.equal(actionProof(t)?.checks[1]?.suffix, ".details");
  const p = JSON.parse(t.preconditions);
  for (const change of [{ checklist: { ...p.checklist, isChecked: true } }, { checklist: { ...p.checklist, key: "existing" } },
    { fields: ["checklist"] }, { guard: "reread" }, { consumes: {} }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, preflights: t.preflights.slice(0, 1) }));
});
