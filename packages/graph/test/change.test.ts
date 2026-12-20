import assert from "node:assert/strict";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import { createHash } from "node:crypto";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange, isChangeContract, type ChangeSpec } from "../src/change.ts";
import { reads as taskReads } from "../src/reads/tasks.ts";
import { defineRead } from "../src/contracts.ts";
import { object } from "../src/mail.ts";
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
  const [first] = Object.entries(spec.consumes);
  const producer = taskReads.find(read => read.right.id === "tasks.planner.plans" && first?.[1].from[0] === read.right.id) ?? defineRead({
    op: first?.[1].from[0] ?? "tasks.lists", label, source: spec.source, description: "List items.",
    terms: "items", topic: spec.topic, revision: "1", effect: "read", scope: "Tasks.Read", method: "GET",
    target: "me", version: "v1.0", path: todo ? "/me/todo/lists" : "/me/planner/tasks",
    operationId: todo ? "me.todo.ListLists" : "me.planner.ListTasks",
    documentation: todo ? "todo-list-lists" : "planneruser-list-tasks", example: {}, paging: "page",
    fields: { id: "id" }, produces: { field: "id", kind: first?.[1].kind ?? "list" },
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
    if (wire.method === "GET" && new URL(wire.url).pathname === "/v1.0" + producer.transport.path) {
      return Response.json({ value: [{ ...row, createdDateTime: null }] });
    }
    calls.push(wire);
    const response = responses.shift();
    if (!response) throw Error("Lost response");
    return response;
  });
  const ref = (await reader.read(grant, producer.right.id, {})).items[0]?.id;
  const args = { ...spec.example, ...(first && { [first[0]]: ref }) };
  const plan = () => contract.plan(grant, args, reader);
  return { calls, grant, reader, contract, args, plan };
}

test("trusted pins, typed fields and exact authority are required before Graph I/O", async t => {
  const { grant, reader, contract, args, calls, plan } = await fixture(t, patch);
  assert.ok(isChangeContract(contract));
  assert.deepEqual(contract.requiresRights, []);
  assert.ok(Object.isFrozen(contract.requiresRights));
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

test("pre-revision change limits cannot authorize the new receipt contract", async t => {
  const { plan, calls, grant, contract } = await fixture(t, create);
  const { transport, guidance, operation, right } = contract;
  const prior = JSON.parse(transport.preconditions);
  delete prior.receiptRevision;
  const legacy = { ...transport, preconditions: JSON.stringify(prior) };
  const limits = createHash("sha256").update(JSON.stringify([1, legacy, guidance, operation.label.en])).digest("base64url");
  assert.notEqual(right.limits, limits);
  assert.equal(plan().transportRevision, right.limits);
  grant.rights = grant.rights.map(r => r.id === right.id ? { ...r, limits } : r);
  assert.throws(plan, { code: "unavailable" });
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
  assert.deepEqual(await result, { status: "Accepted" });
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

test("conditional DELETE keeps a contradictory acknowledgment uncertain and consumes the prepared request", async t => {
  const { plan, calls } = await fixture(t, remove, Response.json(row),
    new Response(null, { status: 204, headers: { "Content-Range": "bytes 0-1/2" } }));
  const effect = plan();
  const run = effect.prepare(await effect.review(), "synthetic");
  assert.deepEqual(await run(), { status: "Unknown" });
  await assert.rejects(run());
  assert.deepEqual(calls.map(wire => wire.method), ["GET", "DELETE"]);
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
  assert.throws(() => defineChange({ ...finish, complete: "status" as const }));
  assert.throws(() => contract.plan(grant, { ...args, percentComplete: 100 }, reader));
  assert.throws(() => defineChange(patch).plan(grant, { ...args, title: "T" }, reader));
  assert.deepEqual(JSON.parse(contract.transport.preconditions).fixed, { percentComplete: 100 });
  for (let i = 0; i < 5; i++) await assert.rejects(plan().review());
  const effect = plan();
  const review = await effect.review();
  assert.match(JSON.stringify(review), /Old.*20.*100/);
  assert.equal((await effect.prepare(review, "synthetic")()).status, "Accepted");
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

const rootFolder = {
  op: "mail.folders.create", topic: "mail.folders", label: { en: "Create folder", es: "Crear carpeta", ja: "フォルダーを作成" },
  terms: "folders", source: "Outlook", description: "Create a folder.", revision: "1", scope: "Mail.ReadWrite",
  version: "v1.0", target: "me", method: "POST", status: 201, path: "/me/mailFolders",
  operationId: "me.CreateMailFolders", documentation: "user-post-mailfolders", guard: "create",
  guidance: { consequence: "Adds a folder in your mailbox.", reconcile: "Check Outlook.", changed: "Review the folder again." },
  fields: ["displayName"], ids: {}, consumes: {}, example: { displayName: "Project" },
} as const satisfies ChangeSpec;
const master = {
  ...rootFolder, op: "mail.categories.create", path: "/me/outlook/masterCategories", scope: "MailboxSettings.ReadWrite",
  operationId: "me.outlook.CreateMasterCategories", documentation: "outlookuser-post-mastercategories",
  fields: ["displayName", "color"], example: { displayName: "Project", color: "preset24" },
} as const satisfies ChangeSpec;

for (const spec of [rootFolder, master]) {
  test(spec.op + " pins root location, grants and body without preflight or retry", async t => {
    const { contract, calls, grant, plan, reader } = await fixture(t, spec,
      Response.json({ ...spec.example, id: "created" }, { status: 201 }));
    assert.equal(contract.requiresProof, false);
    assert.deepEqual(contract.preflights, []);
    assert.throws(() => defineChange({ ...spec, path: spec.path + "/other" }));
    assert.throws(() => defineChange({ ...spec, version: "beta" as const }));
    assert.throws(() => contract.plan(grant, { ...spec.example, color: "preset25" }, reader));
    assert.throws(() => contract.plan(grant, { ...spec.example, parentFolderId: "other" }, reader));
    for (const status of ["Completed", "Unknown"]) {
      const effect = plan();
      const review = await effect.review();
      assert.equal(review.fields[0]?.value, spec.path);
      const run = effect.prepare(review, "synthetic");
      assert.equal((await run()).status, status);
      await assert.rejects(run());
    }
    grant.rights = [{ ...contract.right, scopes: ["Mail.Read"] }];
    assert.throws(plan);
    assert.deepEqual(calls.map(r => r.method), ["POST", "POST"]);
    assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0" + spec.path);
    assert.deepEqual(await calls[0]?.json(), spec.example);
  });
}

test("child folder confirmation requires the resolved parent on the new item", async t => {
  const parent = "/me/mailFolders/{mailFolder-id}";
  const child = { ...rootFolder, op: "mail.folders.createChild", guard: "reread", path: parent + "/childFolders",
    operationId: "me.mailFolders.CreateChildFolders", documentation: "mailfolder-post-childfolders",
    ids: { "mailFolder-id": "folderId" }, consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.targets"] } },
    preflight: { path: parent, operationId: "me.GetMailFolders", documentation: "mailfolder-get", display: "displayName" },
    parentField: "parentFolderId", example: { folderId: "parent", displayName: "Project" } } as const;
  const { plan } = await fixture(t, child, ...["abc", "other", undefined].flatMap(parentFolderId => [
    Response.json(row), Response.json({ id: "child", displayName: "Project", parentFolderId }, { status: 201 }),
  ]));
  for (const status of ["Completed", "Unknown", "Unknown"]) {
    const effect = plan();
    assert.equal((await effect.prepare(await effect.review(), "synthetic")()).status, status);
  }
});

const msg = "/me/messages/{message-id}";
const organize = {
  ...rootFolder, op: "mail.messages.organize", path: msg, version: "beta", method: "PATCH", status: 200,
  guard: "reread", operationId: "me.UpdateMessages", documentation: "message-update",
  preflight: { path: msg, operationId: "me.GetMessages", documentation: "message-get", display: "subject", scope: "Mail.Read" },
  ids: { "message-id": "messageId" }, consumes: { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } },
  fields: ["categories", "flag"], example: { messageId: "msg", categories: ["New"] },
} as const satisfies ChangeSpec;

test("message organization binds one selected field and refuses date loss, untyped content or wrong read authority", async t => {
  const original = { id: "abc", subject: null, categories: ["Old"], flag: { flagStatus: "notFlagged" } };
  const { grant, args, reader, contract, calls } = await fixture(t, organize,
    Response.json(original), Response.json({ ...original, categories: [] }),
    Response.json({ ...original, flag: { flagStatus: "flagged", dueDateTime: {} } }),
    Response.json(original), Response.json({ ...original, flag: { flagStatus: "flagged" } }));
  const messageId = args.messageId;
  const flag = { flagStatus: "flagged" };
  assert.equal(contract.preflights[0]?.scope, "Mail.Read");
  assert.deepEqual(contract.right.scopes, ["Mail.ReadWrite"]);
  assert.throws(() => defineChange({ ...organize, preflight: { ...organize.preflight, scope: "Other.Read" } }));
  for (const fields of [{}, { categories: [""] }, { categories: ["X","X"] }, { flag: { ...flag, dueDateTime: null } },
    { flag: { flagStatus: "complete" } }, { subject: "new" }]) {
    assert.throws(() => contract.plan(grant, { messageId, ...fields }, reader));
  }
  const clear = contract.plan(grant, { messageId, categories: [] }, reader);
  assert.equal((await clear.prepare(await clear.review(), "synthetic")()).status, "Completed");
  assert.deepEqual(await calls[1]?.json(), { categories: [] });
  const mark = contract.plan(grant, { messageId, flag }, reader);
  await assert.rejects(mark.review());
  assert.equal((await mark.prepare(await mark.review(), "synthetic")()).status, "Completed");
  assert.deepEqual(await calls[4]?.json(), { flag });
});

test("only the pinned ShortNotes pair allows a subject change", async t => {
  const path = "/me/notes/{note-id}";
  const spec = { ...organize, op: "mail.notes.rename", version: "v1.0", scope: "ShortNotes.ReadWrite",
    path, operationId: "me.UpdateNotes", documentation: "note-update", fields: ["subject"],
    preflight: { path, operationId: "me.GetNotes", documentation: "note-get", display: "subject" },
    ids: { "note-id": "noteId" }, consumes: { noteId: { kind: "mail.note", from: ["mail.notes.get"] } },
    example: { noteId: "abc", subject: "New" } } as const;
  const { plan, calls } = await fixture(t, spec, Response.json({ id: "abc", subject: null }),
    Response.json({ id: "abc", subject: "New" }));
  assert.throws(() => defineChange({ ...spec, scope: "Mail.ReadWrite" }));
  assert.throws(() => defineChange({ ...spec, path: msg, preflight: { ...spec.preflight, path: msg } }));
  const change = plan();
  assert.equal((await change.prepare(await change.review(), "synthetic")()).status, "Completed");
  assert.deepEqual(await calls[1]?.json(), { subject: "New" });
});

test("settings preflight cannot enable an Inbox rule or widen the grant", async t => {
  const path = "/me/mailFolders/inbox/messageRules/{messageRule-id}";
  const spec = { ...organize, op: "mail.rules.disable", version: "v1.0", scope: "MailboxSettings.ReadWrite", path,
    operationId: "v1.0:api/messagerule-update.md#PATCH /me/mailFolders/inbox/messageRules/{}",
    documentation: "messagerule-update", fields: ["isEnabled"],
    preflight: { path, operationId: "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}",
      documentation: "messagerule-get", display: "displayName", scope: "MailboxSettings.Read" },
    ids: { "messageRule-id": "ruleId" }, consumes: { ruleId: { kind: "mail.rule", from: ["mail.rules.get"] } },
    example: { ruleId: "abc", isEnabled: false } } as const;
  const { args, grant, reader, plan, contract, calls } = await fixture(t, spec,
    ...[{ isEnabled: false }, { isReadOnly: true }, { hasError: true }, { hasError: undefined }, {}, { isEnabled: false }].map(extra =>
      Response.json({ ...row, isEnabled: true, hasError: false, isReadOnly: false, ...extra })));
  assert.throws(() => contract.plan(grant, { ...args, isEnabled: true }, reader));
  assert.throws(() => defineChange({ ...spec, preflight: { ...spec.preflight, scope: "Mail.Read" } }));
  for (let i = 0; i < 4; i++) await assert.rejects(plan().review());
  const change = plan();
  const approved = await change.review();
  assert.doesNotMatch(JSON.stringify(approved.fields), /hasError|isReadOnly/);
  assert.match(calls[0]?.url ?? "", /isReadOnly%2ChasError/);
  assert.equal((await change.prepare(approved, "synthetic")()).status, "Completed");
  assert.deepEqual(await calls[5]?.json(), { isEnabled: false });
});

test("a master category change binds the exact reviewed palette entry", async t => {
  const path = "/me/outlook/masterCategories/{outlookCategory-id}";
  const spec = { ...organize, op: "mail.categories.recolor", version: "v1.0", scope: "MailboxSettings.ReadWrite", path,
    operationId: "me.outlook.UpdateMasterCategories", documentation: "outlookcategory-update", fields: ["color"],
    preflight: { path, operationId: "me.outlook.GetMasterCategories", documentation: "outlookcategory-get",
      display: "displayName", scope: "MailboxSettings.Read" },
    ids: { "outlookCategory-id": "categoryId" },
    consumes: { categoryId: { kind: "mail.category", from: ["mail.categories.get"] } },
    example: { categoryId: "abc", color: "none" } } as const;
  const { plan } = await fixture(t, spec, Response.json({ ...row, color: "preset24" }), Response.json({ ...row, color: "preset2" }));
  const effect = plan();
  assert.equal((await effect.prepare(await effect.review(), "synthetic")()).status, "Unknown");
});

const postComment = { ...patch, op: "tasks.planner.postComment", method: "POST", status: 201, guard: "reread",
  path: task + "/messages", operationId: "planner.tasks.CreateMessages", documentation: "plannertask-post-messages",
  label: { en: "Post comment", es: "Comentar", ja: "コメントを投稿" },
  guidance: { ...patch.guidance, consequence: "Plan members may receive notifications." },
  version: "beta", fields: ["content"], parentField: "parentEntityId",
  ids: { "plannerTask-id": "plannerTaskId" }, consumes: { plannerTaskId: {
    kind: "tasks.planner.task", from: ["tasks.planner.assigned"], global: true } },
  example: { plannerTaskId: "abc", content: "Ready. Please review." },
} as const satisfies ChangeSpec;

test("Planner comments pin one task, no mentions, exact text and a distinct message", async t => {
  const { content } = postComment.example;
  const message = { id: "msg", content, parentEntityId: "abc", mentions: [], messageType: "richTextHtml" };
  const { contract, args, grant, reader, calls, plan } = await fixture(t, postComment,
    ...[{}, { parentEntityId: "other" }, { content: "other" }, { mentions: [{}] }, { mentions: undefined },
      { id: "abc" }].flatMap(changes => [Response.json(row), Response.json({ ...message, ...changes }, { status: 201 })]));
  for (const value of ["<b>hi</b>", "&#64;A", "@Pat", "x\n", "x\u202e", "test.example", "https://test", "a".repeat(1025)]) {
    assert.throws(() => contract.plan(grant, { ...args, content: value }, reader));
  }
  assert.throws(() => defineChange({ ...postComment, version: "v1.0" as const }));
  assert.throws(() => defineChange({ ...postComment, fields: ["title"] as const }));
  for (let i = 0; i < 6; i++) {
    const effect = plan();
    const review = await effect.review();
    assert.match(JSON.stringify(review.fields), /Old.*Ready/);
    const outcome = await effect.prepare(review, "synthetic")();
    assert.equal(outcome.status, i ? "Unknown" : "Completed");
  }
  assert.equal(calls.length, 12);
  assert.equal(calls[1]?.url, "https://graph.microsoft.com/beta/planner/tasks/abc/messages");
  assert.deepEqual(await calls[1]?.json(), { content });
});

test("only closed mail actions receive the compiler brand and fixed 202 approval metadata", () => {
  for (const mailAction of ["mail.recall", "mail.unsubscribe", "mail.folders.markRead"] as const) {
    const action = defineChange({ mailAction });
    assert.ok(isChangeContract(action));
    assert.equal(action.right.id, mailAction);
    assert.equal(action.right.effect, mailAction === "mail.unsubscribe" ? "send" : "write");
    assert.equal(action.transport.version, "beta");
    assert.equal(action.transport.method, "POST");
    const pinned = JSON.parse(action.transport.preconditions);
    assert.equal(pinned.status, 202);
    assert.deepEqual(pinned.requiresRights, action.requiresRights);
    assert.deepEqual(pinned.preflights, action.preflights);
    assert.equal(action.preflights.length, mailAction === "mail.recall" ? 2 : 1);
    assert.equal(pinned.ownOid, mailAction === "mail.unsubscribe");
    assert.ok(!isChangeContract({ ...action, requiresRights: [] }));
    for (const extra of [{ url: "https://example.test" }, { userId: "other" }, { method: "GET" }, { requiresRights: [] }]) {
      assert.throws(() => defineChange({ mailAction, ...extra }));
    }
  }
});

test("compiled prerequisites require every protected source and destination plus explicit actions", () => {
  const root = defineChange(rootFolder);
  assert.ok(!("requiresAny" in root.right) && !("requiresRights" in root.right));
  const change = defineChange({ ...patch, consumes: { task: { kind: "task", from: ["tasks.assigned", "tasks.project"] } } });
  assert.deepEqual(change.right.requiresAny, [["tasks.assigned", "tasks.project"]]);
  assert.ok(Object.isFrozen(change.right.requiresAny) && Object.isFrozen(change.right.requiresAny?.[0]));
  const forward = defineChange({ teamsAction: "forwardReply" });
  assert.ok(isChangeContract(forward));
  assert.deepEqual(forward.right.requiresAny, [["teams.joined"], ["teams.channels"], ["teams.posts"], ["teams.replies"], ["teams.chats"]]);
  assert.deepEqual(forward.right.requiresRights, forward.requiresRights);
  assert.ok(forward.right.requiresRights?.some(id => id === "teams.postChat"));
  const unsubscribe = defineChange({ mailAction: "mail.unsubscribe" });
  assert.deepEqual(unsubscribe.right.requiresRights, ["mail.read", "mail.send", "mail.remove"]);
  assert.deepEqual(unsubscribe.right.requiresAny, [["mail.messages.targets"]]);
  const rights = ["mail.messages.targets", "mail.read", "mail.send", "mail.remove"].map(id => ({
    id, effect: id === "mail.send" ? "send" : id === "mail.remove" ? "write" : "read",
    revision: "1", scopes: [], label: id, description: id,
  }));
  const all = [...rights, unsubscribe.right];
  for (const mode of ["selected", "eligible"] as const) {
    assert.ok(reachable(all, mode).includes(unsubscribe.right));
    for (const missing of rights) assert.ok(!reachable(all.filter(item => item !== missing), mode).includes(unsubscribe.right));
  }
});

const inPlan = { ...patch, method: "POST", status: 201, guard: "reread", parentField: "planId",
  ids: { "plannerPlan-id": "plannerPlanId" },
  consumes: { plannerPlanId: { kind: "tasks.planner.plan", from: ["tasks.planner.plans"] } },
  preflight: { path: "/planner/plans/{plannerPlan-id}", display: "title",
    operationId: "planner.GetPlans", documentation: "plannerplan-get" } } as const;
const newTask = { ...inPlan, op: "tasks.planner.createTask", path: "/planner/tasks",
  operationId: "planner.CreateTasks", documentation: "planner-post-tasks",
  fields: ["title"], example: { plannerPlanId: "abc", title: "Agenda" } } as const;
const newBucket = { ...inPlan, op: "tasks.planner.createBucket", path: "/planner/buckets",
  operationId: "planner.CreateBuckets", documentation: "planner-post-buckets",
  fields: ["name"], example: { plannerPlanId: "abc", name: "Agenda" } } as const;

for (const spec of [newTask, newBucket]) {
  test(spec.op + " sends only the approved fields into the verified plan", async t => {
    const [key] = spec.fields;
    const item = { id: "created", planId: "abc", [key]: "Agenda", orderHint: "normalized" };
    const { contract, plan, grant, args, reader, calls } = await fixture(t, spec,
      ...[item, { ...item, planId: "other" }, { ...item, id: "abc" }, { ...item, [key]: "changed" }].flatMap(data =>
        [Response.json(row), Response.json(data, { status: 201 })]));
    assert.deepEqual(contract.right.scopes, ["Tasks.ReadWrite"]);
    assert.deepEqual(contract.right.requiresAny, [["tasks.planner.plans"]]);
    for (const extra of [{ planId: "abc" }, { plannerPlanId: "abc" }, { assignments: {} }, { orderHint: " !" }, { bucketId: "other" }]) {
      assert.throws(() => contract.plan(grant, { ...args, ...extra }, reader));
    }
    assert.throws(() => defineChange({ ...spec, path: "/planner/other" }));
    assert.throws(() => defineChange({ ...spec, consumes: { plannerPlanId: { kind: "tasks.planner.plan", from: ["tasks.other"] } } }));
    for (let i = 0; i < 4; i++) {
      const change = plan();
      const review = await change.review();
      assert.match(JSON.stringify(review.fields), /plannerPlanId.*abc.*Current title.*Old.*Agenda/);
      const outcome = await change.prepare(review, "synthetic")();
      assert.equal(outcome.status, i ? "Unknown" : "Completed");
    }
    assert.equal(calls.length, 8);
    assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/planner/plans/abc?%24select=id%2Ctitle");
    assert.equal(calls[1]?.url, "https://graph.microsoft.com/v1.0" + spec.path);
    assert.equal(calls[1]?.method, "POST");
    assert.deepEqual(await calls[1]?.json(), { planId: "abc", [key]: "Agenda", ...(key === "name" && { orderHint: " !" }) });
  });
}

test("a substituted plan, changed title or withdrawn producer prevents creation", async t => {
  const { grant, plan, calls, contract } = await fixture(t, newTask,
    Response.json({ ...row, id: "other" }), Response.json(row), Response.json({ ...row, title: "New" }));
  const change = plan();
  await assert.rejects(change.review());
  const review = await change.review();
  await change.review();
  assert.throws(() => change.prepare(review, "synthetic"));
  grant.rights = [contract.right];
  await assert.rejects(plan().review());
  assert.deepEqual(calls.map(wire => wire.method), ["GET", "GET", "GET"]);
});

test("personal list creation is confined to the signed-in user's root and display name", async t => {
  const spec = { ...rootFolder, op: "tasks.todo.createList", path: "/me/todo/lists", scope: "Tasks.ReadWrite",
    operationId: "me.todo.CreateLists", documentation: "todo-post-lists" } as const;
  const { grant, reader, plan, calls, contract } = await fixture(t, spec, Response.json({ ...spec.example, id: "list" }, { status: 201 }));
  assert.equal(contract.requiresProof, false);
  assert.deepEqual(contract.right.scopes, ["Tasks.ReadWrite"]);
  assert.throws(() => contract.plan(grant, { ...spec.example, isShared: true }, reader));
  assert.throws(() => defineChange({ ...spec, path: "/users/other/todo/lists" }));
  assert.throws(() => defineChange({ ...spec, fields: ["name"] as const }));
  const effect = plan();
  assert.equal((await effect.prepare(await effect.review(), "synthetic")()).status, "Completed");
  assert.equal(calls.length, 1);
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/me/todo/lists");
  assert.deepEqual(await calls[0]?.json(), { displayName: "Project" });
});

const addStep = { ...patch, op: "tasks.planner.addStep", path: task + "/details", documentation: "plannertaskdetails-update",
  operationId: "planner.tasks.UpdateDetails", ids: postComment.ids, consumes: postComment.consumes,
  label: { en: "Add step", es: "Agregar paso", ja: "手順を追加" },
  example: { plannerTaskId: "abc", title: "Prepare agenda" } } as const satisfies ChangeSpec;
const existingKey = "aaaaaaaa-0000-4000-8000-000000000001";
const details = { id: "abc", "@odata.etag": 'W/"details"', checklist: {
  [existingKey.toUpperCase()]: { title: "Unrelated private step", isChecked: true },
} };

test("Planner approves exactly one unchecked checklist item and uses the details version", async t => {
  const { contract, args, grant, reader, plan, calls } = await fixture(t, addStep,
    Response.json(row), Response.json(details), Response.json(row), Response.json(details), new Response(null, { status: 204 }));
  assert.deepEqual(contract.right.scopes, ["Tasks.ReadWrite"]);
  assert.deepEqual(contract.preflights.map(p => p.operationId), ["planner.GetTasks", "planner.tasks.GetDetails"]);
  for (const input of [{ title: "  " }, { title: "Line\nbreak" }, { id: existingKey }, { checklist: {} }, { orderHint: " !" },
    { isChecked: false }, { key: existingKey }, { "@odata.type": "other" }, { plannerTaskId: "abc" }]) {
    assert.throws(() => contract.plan(grant, { ...args, ...input }, reader));
  }
  assert.throws(() => defineChange({ ...addStep, guard: "reread" as const }));
  assert.throws(() => defineChange({ ...addStep, fields: ["name"] as const }));
  const approved = await plan().review();
  assert.match(JSON.stringify(approved.fields), /Old.*New checklist title.*Prepare agenda.*New isChecked.*false/);
  assert.doesNotMatch(JSON.stringify(approved), /Unrelated|a334b3cc/i);
  const final = plan();
  assert.deepEqual(await final.review(), approved);
  const run = final.prepare(approved, "synthetic");
  assert.deepEqual(await run(), { status: "Accepted" });
  await assert.rejects(run());
  const wire = calls[4];
  assert.equal(calls.length, 5);
  assert.equal(wire?.method, "PATCH");
  assert.equal(wire?.url, "https://graph.microsoft.com/v1.0/planner/tasks/abc/details");
  assert.equal(calls[3]?.url, wire?.url);
  assert.equal(wire?.headers.get("If-Match"), details["@odata.etag"]);
  const payload = await wire?.json();
  assert.ok(object(payload) && object(payload.checklist));
  assert.deepEqual(Object.keys(payload), ["checklist"]);
  const [key] = Object.keys(payload.checklist);
  assert.ok(key && key !== existingKey && /^[a-f0-9-]{36}$/.test(key));
  assert.deepEqual(payload.checklist, { [key]: { "@odata.type": "microsoft.graph.plannerChecklistItem",
    isChecked: false, title: "Prepare agenda" } });
});

test("Planner rejects invalid details, changed versions and generated key collisions before PATCH", async t => {
  const invalid = [{ id: "other" }, { "@odata.etag": undefined }, { "@odata.etag": "*" },
    { checklist: [] }, { checklist: { invalid: {} } }, { checklist: { ...details.checklist, [existingKey]: {} } }];
  const { plan, calls } = await fixture(t, addStep, ...[...invalid, {}, { "@odata.etag": '"later"' }, {}].flatMap(changes =>
    [Response.json(row), Response.json({ ...details, ...changes })]));
  for (const _ of invalid) await assert.rejects(plan().review());
  const first = await plan().review();
  const second = plan();
  await second.review();
  assert.throws(() => second.prepare(first, "synthetic"));
  const retry = plan();
  const approved = await retry.review();
  t.mock.method(crypto, "randomUUID", () => existingKey);
  assert.throws(() => retry.prepare(approved, "synthetic"));
  assert.ok(calls.every(call => call.method === "GET"));
});

test("Planner never resubmits the generated step on conflict, unexpected success or lost response", async t => {
  const pair = () => [Response.json(row), Response.json(details)];
  const { plan, calls } = await fixture(t, addStep, ...pair(), new Response(null, { status: 412 }),
    ...pair(), Response.json({ id: "abc" }), ...pair());
  for (const expected of [{ status: "Rejected", conflict: true }, { status: "Unknown" }, { status: "Unknown" }]) {
    const effect = plan();
    const run = effect.prepare(await effect.review(), "synthetic");
    assert.deepEqual(await run(), expected);
    await assert.rejects(run());
  }
  assert.equal(calls.filter(call => call.method === "PATCH").length, 3);
});
