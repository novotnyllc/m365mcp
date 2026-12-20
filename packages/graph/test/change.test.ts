import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange, isChangeContract, type ChangeSpec } from "../src/change.ts";
import { defineRead } from "../src/contracts.ts";
import { MailReader, type GraphGrant, type CursorStore } from "../src/transport.ts";

const task = "/planner/tasks/{plannerTask-id}";
const label = { en: "Rename task", es: "Cambiar nombre", ja: "タスク名を変更" };
const patch = {
  op: "tasks.planner.rename", source: "Planner", topic: "tasks.planner", terms: "rename", label,
  description: "Rename a task.", revision: "1", scope: "Tasks.ReadWrite", target: "planner",
  guidance: { consequence: "Plan members see the new title.", reconcile: "Check Planner.", changed: "Review the latest task." },
  version: "v1.0", path: task, operationId: "planner.UpdateTasks", documentation: "plannertask-update",
  ids: { "plannerTask-id": "task" }, consumes: { task: { kind: "task", from: ["tasks.assigned"], global: true } },
  preflight: { path: task, operationId: "planner.GetTasks", documentation: "plannertask-get", display: "title" },
  method: "PATCH", status: 204, fields: ["title"], guard: "etag", example: { task: "abc", title: "New" },
} as const satisfies ChangeSpec;
const remove = {
  ...patch, op: "tasks.planner.remove", method: "DELETE", operationId: "planner.DeleteTasks",
  documentation: "plannertask-delete", fields: [], example: { task: "abc" },
  guidance: { ...patch.guidance, consequence: "Delete this task for all plan members." },
  label: { en: "Delete task", es: "Eliminar tarea", ja: "タスクを削除" },
} as const satisfies ChangeSpec;
const lists = "/me/todo/lists/{todoTaskList-id}";
const create = {
  ...patch, op: "tasks.todo.create", source: "To Do", topic: "tasks.todo", target: "me", method: "POST", status: 201,
  path: lists + "/tasks", operationId: "me.todo.lists.CreateTasks", documentation: "todotasklist-post-tasks",
  label: { en: "Create task", es: "Crear tarea", ja: "タスクを作成" }, description: "Create a task.",
  guidance: { consequence: "List members see the task.", reconcile: "Check To Do.", changed: "Review the latest list." },
  ids: { "todoTaskList-id": "list" }, consumes: { list: { kind: "list", from: ["tasks.lists"] } },
  preflight: { path: lists, operationId: "me.todo.GetLists", documentation: "todotasklist-get", display: "displayName" },
  guard: "reread", example: { list: "abc", title: "New" },
} as const satisfies ChangeSpec;
const row = { id: "abc", title: "Old", displayName: "List", "@odata.etag": 'W/"1"', details: "PRIVATE" };

async function fixture(t: TestContext, spec: ChangeSpec, ...responses: Response[]) {
  const contract = defineChange(spec);
  const todo = spec.target === "me";
  const producer = defineRead({
    op: todo ? "tasks.lists" : "tasks.assigned", label, source: spec.source, description: "List items.",
    terms: "items", topic: spec.topic, revision: "1", effect: "read", scope: "Tasks.Read", method: "GET",
    target: "me", version: "v1.0", path: todo ? "/me/todo/lists" : "/me/planner/tasks",
    operationId: todo ? "me.todo.ListLists" : "me.planner.ListTasks",
    documentation: todo ? "todo-list-lists" : "planneruser-list-tasks", example: {}, paging: "page",
    fields: { id: "id" }, produces: { field: "id", kind: todo ? "list" : "task" },
  });
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  };
  const reader = new MailReader(() => cursors, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  }, [producer]);
  const grant: GraphGrant = {
    identity: { tid: "t", oid: "o" }, clientId: "client", lineage: "one", generation: 1, revision: 1, rev: "current",
    rights: [producer.right, contract.right], policyVersion: "p", recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  t.mock.method(globalThis, "fetch", async (wire: Request) => {
    if (new URL(wire.url).pathname === "/v1.0" + producer.transport.path) return Response.json({ value: [row] });
    calls.push(wire);
    const response = responses.shift();
    if (!response) throw Error("Lost response");
    return response;
  });
  const ref = (await reader.read(grant, producer.right.id, {})).items[0]?.id;
  const args = { ...spec.example, [todo ? "list" : "task"]: ref };
  const plan = () => contract.plan(grant, args, reader);
  return { calls, grant, reader, contract, args, plan };
}

test("trusted pins, typed fields and exact authority are required before Graph I/O", async t => {
  const { grant, reader, contract, args, calls, plan } = await fixture(t, patch);
  assert.ok(isChangeContract(contract));
  assert.ok(!isChangeContract({ ...contract }));
  assert.equal(contract.preflights[0]?.consumer, contract.transport.operationId);
  for (const change of [{ path: task + "/send" }, { path: "https://example.test" }, { scope: "one two" },
    { consumes: {} }, { documentation: "" }, { fields: ["title", "title"] as const }]) {
    assert.throws(() => defineChange({ ...patch, ...change }));
  }
  for (const overrides of [{ task: "abc" }, { task: "../other" }, { title: "x".repeat(256) }, { title: null },
    { title: "new\ntext" }, { body: {} }, { url: "https://example.test" }, { version: "beta" }, { userId: "other" }]) {
    assert.throws(() => contract.plan(grant, { ...args, ...overrides }, reader));
  }
  grant.lineage = "other";
  await assert.rejects(plan().review());
  grant.lineage = "one";
  for (const change of [{ id: "other" }, { effect: "read" }, { revision: "2" }, { scopes: [] }, { limits: "changed" }]) {
    grant.rights = [{ ...contract.right, ...change }];
    assert.throws(plan);
  }
  assert.equal(calls.length, 0);
});

test("preflight binds projected fields, exact weak ETag and immutable PATCH to one dispatch", async t => {
  const { plan, calls } = await fixture(t, patch, Response.json(row), new Response(null, { status: 204 }));
  const effect = plan();
  const review = await effect.review();
  assert.match(JSON.stringify(review), /Old.*New/);
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE|ref_/);
  const run = effect.prepare(review, "synthetic");
  assert.throws(() => effect.prepare(review, "synthetic"));
  const result = run();
  assert.equal(calls.length, 2);
  assert.deepEqual(await result, { status: "Completed" });
  await assert.rejects(run());
  await assert.rejects(effect.review());
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/planner/tasks/abc?%24select=id%2Ctitle");
  assert.equal(calls[1]?.url, "https://graph.microsoft.com/v1.0/planner/tasks/abc");
  assert.equal(calls[1]?.method, "PATCH");
  assert.equal(calls[1]?.headers.get("If-Match"), 'W/"1"');
  assert.deepEqual(await calls[1]?.json(), { title: "New" });
});

test("missing, unsafe and conflicting tags or another target stop before dispatch", async t => {
  const { plan, calls } = await fixture(t, patch, Response.json({ ...row, id: "other" }),
    Response.json({ ...row, "@odata.etag": "*" }), Response.json({ ...row, "@odata.etag": undefined }),
    Response.json(row, { headers: { ETag: '"other"' } }));
  for (let i = 0; i < 4; i++) await assert.rejects(plan().review());
  assert.ok(calls.every(wire => wire.method === "GET"));
});

test("review changes and producer withdrawal invalidate preparation", async t => {
  const { plan, grant, contract, calls } = await fixture(t, patch, Response.json(row),
    Response.json({ ...row, "@odata.etag": '"2"' }), Response.json(row));
  const effect = plan();
  const first = await effect.review();
  const second = await effect.review();
  assert.equal(first.target, second.target);
  assert.throws(() => effect.prepare(first, "synthetic"));
  const current = await effect.review();
  grant.rights = [contract.right];
  assert.throws(() => effect.prepare(current, "synthetic"));
  assert.equal(calls.length, 3);
});

test("conditional DELETE conflict and ambiguous failure each stop without retry or cross-version fallback", async t => {
  const { plan, calls } = await fixture(t, { ...remove, version: "beta" }, Response.json(row), new Response(null, { status: 412 }),
    Response.json(row), new Response(null, { status: 503 }), Response.json(row));
  for (const status of ["Rejected", "Unknown"]) {
    const effect = plan();
    const outcome = await effect.prepare(await effect.review(), "synthetic")();
    assert.equal(outcome.status, status);
    if (status === "Rejected") assert.equal(outcome.conflict, true);
  }
  assert.ok(calls.every(wire => wire.url.startsWith("https://graph.microsoft.com/beta/")));
  assert.deepEqual(calls.map(wire => wire.method), ["GET", "DELETE", "GET", "DELETE"]);
  assert.equal(calls[1]?.body, null);
});

test("child creation checks parent and returned fields, never retries a lost or mismatched response", async t => {
  const { plan, calls } = await fixture(t, create, Response.json(row), Response.json({ id: "child", title: "New" }, { status: 201 }),
    Response.json(row), Response.json({ id: "child", title: "Other" }, { status: 201 }), Response.json(row));
  for (const status of ["Completed", "Unknown", "Unknown"]) {
    const effect = plan();
    const review = await effect.review();
    assert.match(JSON.stringify(review), /no atomic version check/);
    const outcome = await effect.prepare(review, "synthetic")();
    assert.equal(outcome.status, status);
    if (status === "Unknown") assert.equal(outcome.id, undefined);
  }
  assert.deepEqual(calls.map(wire => wire.method), ["GET", "POST", "GET", "POST", "GET", "POST"]);
  assert.equal(calls[1]?.url, "https://graph.microsoft.com/v1.0/me/todo/lists/abc/tasks");
  assert.deepEqual(await calls[1]?.json(), { title: "New" });
});

test("reread compares available versions without sending an unapproved conditional header", async t => {
  const { plan, calls } = await fixture(t, create, Response.json(row), Response.json({ ...row, "@odata.etag": '"2"' }),
    Response.json({ ...row, "@odata.etag": undefined }), Response.json({ id: "child", title: "New" }, { status: 201 }));
  const effect = plan();
  const previous = await effect.review();
  await effect.review();
  assert.throws(() => effect.prepare(previous, "synthetic"));
  const latest = await effect.review();
  assert.equal((await effect.prepare(latest, "synthetic")()).status, "Completed");
  assert.equal(calls[3]?.headers.has("If-Match"), false);
});

test("a representation must match the target and every changed field", async t => {
  const spec = { ...patch, status: 200, fields: ["title", "importance"],
    example: { ...patch.example, importance: "high" } } as const;
  const updated = { ...row, title: "New", importance: "high" };
  const { plan, calls } = await fixture(t, spec, ...[updated, { ...updated, id: "other" },
    { ...updated, importance: "low" }].flatMap(after => [Response.json({ ...row, importance: "normal" }), Response.json(after)]));
  for (const status of ["Completed", "Unknown", "Unknown"]) {
    const effect = plan();
    const approved = await effect.review();
    const outcome = await effect.prepare(approved, "synthetic")();
    assert.equal(outcome.status, status);
  }
  assert.deepEqual(await calls[1]?.json(), { title: "New", importance: "high" });
});

test("an already prepared request does not start after its change right is withdrawn", async t => {
  const { plan, calls, grant, contract } = await fixture(t, patch, Response.json(row));
  const effect = plan();
  const run = effect.prepare(await effect.review(), "synthetic");
  grant.rights = grant.rights.filter(r => r.id !== contract.right.id);
  await assert.rejects(run());
  assert.equal(calls.length, 1);
});

const finish = { ...patch, op: "tasks.planner.complete", complete: "percentComplete",
  fields: [], example: { task: "abc" }, guidance: { ...patch.guidance, consequence: "Complete this task for the whole plan." } } as const;

test("completion requires an exact separate right, verifies title and progress and fixes the wire value", async t => {
  const { plan, args, grant, contract, reader, calls } = await fixture(t, finish,
    ...[100, -1, 1.5, null, "5", 20].map(percentComplete => Response.json({ ...row, percentComplete })),
    new Response(null, { status: 204 }));
  assert.throws(() => defineChange({ ...finish, fields: ["title"] }));
  assert.throws(() => defineChange({ ...finish, complete: "status" }));
  assert.throws(() => contract.plan(grant, { ...args, percentComplete: 100 }, reader));
  assert.throws(() => defineChange(patch).plan(grant, { ...args, title: "T" }, reader));
  assert.deepEqual(JSON.parse(contract.transport.preconditions).fixed, { percentComplete: 100 });
  for (let i = 0; i < 5; i++) await assert.rejects(plan().review());
  const effect = plan();
  const review = await effect.review();
  assert.match(JSON.stringify(review), /Old.*20.*100/);
  assert.equal((await effect.prepare(review, "synthetic")()).status, "Completed");
  assert.deepEqual(await calls.at(-1)?.json(), { percentComplete: 100 });
});

test("To Do completion pins the task and rejects caller-supplied status", async t => {
  const path = lists + "/tasks/{todoTask-id}";
  const spec = { ...finish, op: "tasks.todo.complete", target: "me", path, complete: "status", status: 200,
    guard: "reread", operationId: "me.todo.lists.UpdateTasks", documentation: "todotask-update",
    ids: { ...create.ids, "todoTask-id": "task" }, consumes: { ...create.consumes,
      task: { kind: "task", from: ["tasks.todo.tasks"], parents: ["list"] } },
    preflight: { path, operationId: "me.todo.lists.GetTasks", documentation: "todotask-get", display: "title" },
    example: { list: "L", task: "T" } } as const;
  const { contract, grant, reader } = await fixture(t, spec);
  assert.deepEqual(JSON.parse(contract.transport.preconditions).fixed, { status: "completed" });
  assert.throws(() => contract.plan(grant, { ...contract.operation.example, status: "completed" }, reader));
});
