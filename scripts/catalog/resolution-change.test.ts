import assert from "node:assert/strict";
import test from "node:test";
import { defineChange } from "../../packages/graph/src/change.ts";
import { area } from "./areas/tasks.ts";
import { families, type Source } from "./families.ts";
import { resolveSources, trustedChanges, verifyCoverage, type PreflightProof, type Resolution, type SiblingProof } from "./resolution.ts";

const path = "/planner/tasks/{plannerTask-id}";
const spec = {
  op: "tasks.rename", source: "Planner", topic: "tasks.planner", terms: "rename",
  label: { en: "Rename", es: "Renombrar", ja: "名前の変更" }, description: "Rename a task.",
  revision: "1", scope: "Tasks.ReadWrite", target: "planner", version: "v1.0", path,
  guidance: { consequence: "Visible to the plan.", reconcile: "Check Planner.", changed: "Review again." },
  operationId: "planner.UpdateTasks", documentation: "plannertask-update",
  ids: { "plannerTask-id": "task" }, consumes: { task: { kind: "task", from: ["tasks.assigned"], global: true } },
  preflight: { path, operationId: "planner.GetTasks", documentation: "plannertask-get", display: "title" },
  method: "PATCH", status: 204, fields: ["title"], guard: "etag", example: { task: "abc", title: "New" },
} as const;
const entry = defineChange(spec);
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
function resolve(selection: Resolution, rows = [update, get], scopes = pages, entries = [entry]) {
  const groups = families([{ ...area, rules: area.rules.filter(rule => rule.id === "planner") }], rows);
  return resolveSources(groups, scopes, trustedChanges(entries, []), new Map([["Tasks", [selection]]]));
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

test("one PATCH source can prove a distinct fixed completion with its own authorization and preflight", () => {
  const complete = defineChange({ ...spec, op: "tasks.complete", fields: [], complete: "percentComplete" as const,
    label: { en: "Complete", es: "Completar", ja: "完了" }, example: { task: "abc" } });
  const [check] = complete.preflights;
  assert(check);
  const sibling: SiblingProof = {
    ...complete.transport, sourceId: update.id, kind: "selected", transportId: "tasks.complete",
    familyEffect: "edit, complete, move or reassign", reason: "Set progress to 100 percent",
    preflights: [{ ...check, transportId: check.id, sourceId: get.id, reason: "Check progress and etag" }],
  };
  const run = (second: SiblingProof) => resolve({ ...proof, siblings: [second] }, [update, get], pages, [entry, complete]);
  const result = run(sibling);
  assert.deepEqual(result.map(d => d.kind), ["selected", "pending"]);
  assert.deepEqual(result[0]?.siblings, ["tasks.complete"]);
  assert.throws(() => resolve(proof, [update, get], pages, [entry, complete]), /primary proof/);
  assert.throws(() => run({ ...sibling, preflights: [preflight] }), /preflight/);
  assert.throws(() => run({ ...sibling, authority: proof.authority }), /authorization/);
  assert.throws(() => run({ ...sibling, sourceId: get.id }), /authorization/);
  assert.throws(() => run({ ...sibling, preconditions: proof.preconditions }), /dynamic fields/);
  assert.throws(() => run({ ...sibling, preconditions: sibling.preconditions.replace('"percentComplete":100', '"percentComplete":0') }),
    /completion value/);
});

test("compiled mailbox roots require explicit empty proofs, metadata preflights cite their own GET scope", () => {
  const root = defineChange({
    ...spec, op: "mail.folders.create", method: "POST", path: "/me/mailFolders", status: 201, target: "me",
    scope: "Mail.ReadWrite", operationId: "me.CreateMailFolders", documentation: "user-post-mailfolders",
    guard: "create", fields: ["displayName"], ids: {}, consumes: {}, example: { displayName: "Folder" }, preflight: undefined,
  });
  const path = "/me/messages/{message-id}";
  const edit = defineChange({
    ...spec, op: "mail.messages.organize", target: "me", version: "beta", path, scope: "Mail.ReadWrite",
    operationId: "me.UpdateMessages", documentation: "message-update", status: 200, guard: "reread",
    preflight: { path, operationId: "me.GetMessages", documentation: "message-get", display: "subject", scope: "Mail.Read" },
    ids: { "message-id": "messageId" }, consumes: { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } },
    fields: ["categories", "flag"], example: { messageId: "abc", categories: ["New"] },
  });
  const [check] = edit.preflights;
  assert(check);
  const scopes = new Map<string, string[]>();
  const rows: Source[] = [root.transport, edit.transport, check].map(t => {
    scopes.set(t.version + ":api/" + t.documentation + ".md", [t.scope]);
    return { ...update, kind: "operation", id: t.version + ":" + t.operationId, topic: "Mail",
      selector: "me", version: t.version, method: t.method, operationId: t.operationId, path: t.path,
      documentation: [t.documentation], scopes: [t.scope], parameters: [], body: t.method !== "GET",
      grouped: [], unusual: false };
  });
  const groups = families([{ topic: "Mail", rules: [{ id: "mail", classify: row => ({
    task: "mail", target: "own", effect: row.method === "GET" ? "read" : "write",
  }) }] }], rows);
  const selections = [root, edit].map(({ transport: t, preflights }) => ({
    ...t, sourceId: t.version + ":" + t.operationId, kind: "selected" as const, transportId: t.id,
    familyEffect: "write", reason: "Fixture change", preflights: preflights.map(p => ({
      ...p, transportId: p.id, sourceId: p.version + ":" + p.operationId, reason: "Fixture lookup",
    })),
  }));
  const run = () => resolveSources(groups, scopes, trustedChanges([root, edit], []), new Map([["Mail", selections]]));
  assert.deepEqual(run().map(d => d.kind), ["selected", "selected", "pending"]);
  scopes.set("beta:api/message-get.md", ["Mail.ReadWrite"]);
  assert.throws(run, /delegated scope/);
});
