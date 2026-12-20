import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { changes } from "../../src/changes/tasks.ts";
import { reads } from "../../src/reads/tasks.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const listPath = "/me/todo/lists/ListA%3D";
const todoPath = listPath + "/tasks/TaskA%3D";
const stepPath = todoPath + "/checklistItems/StepA";
const plannerPath = "/planner/tasks/PlanTaskA";
const etag = 'W/"v1"';
const list = { id: "ListA=", displayName: "Shared", isOwner: false, isShared: true, wellknownListName: "none" };
const todo = { id: "TaskA=", title: "Estimate", status: "inProgress", importance: "normal", dueDateTime: null };
const step = { id: "StepA", displayName: "Count", isChecked: false };
const planner = { id: "PlanTaskA", title: "Launch", percentComplete: 40, dueDateTime: null };
const plan = { id: "PlanA", title: "Next", createdDateTime: null };
const bucket = { id: "BucketA", name: "Work", planId: plan.id };

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = crypto.randomUUID();
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "user" }, clientId: "app", lineage: "line", generation: 1, revision: 1,
    rev: "rev", policyVersion: "policy", rights: [...reads, ...changes].map(entry => entry.right), recheck() {},
    dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const queue: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const response = queue.shift();
    if (!response) throw new Error("Receipt lost");
    return response;
  });
  async function reference(op: string, args: object, row: object) {
    queue.push(Response.json({ value: [row] }));
    const result = await reader.read(grant, "tasks." + op, args);
    const id = result.items[0]?.id;
    assert.ok(typeof id === "string" && id.startsWith("ref_"));
    return id;
  }
  const todoListId = await reference("todo.lists", {}, list);
  const todoTaskId = await reference("todo.tasks", { todoListId }, todo);
  const stepId = await reference("todo.checklist", { todoListId, todoTaskId }, step);
  const plannerTaskId = await reference("planner.assigned", {}, planner);
  const plannerPlanId = await reference("planner.plans", {}, plan);
  const plannerBucketId = await reference("planner.buckets", { plannerPlanId }, bucket);
  calls.length = 0;
  function change(op: string, args: object, allowed = grant) {
    const entry = changes.find(item => item.operation.op === "tasks." + op);
    assert.ok(entry);
    return entry.plan(allowed, args, reader);
  }
  return { change, grant, calls, queue, reference, todoListId, todoTaskId, stepId, plannerTaskId, plannerPlanId, plannerBucketId };
}

function current(row: object) {
  return Response.json({ ...row, "@odata.etag": etag, body: "PRIVATE", assignments: { id: "PRIVATE" } });
}

test("each action verifies the exact item or parent, previews one effect and issues one pinned write", async t => {
  const { calls, queue, change, todoListId, todoTaskId, stepId, plannerTaskId, plannerPlanId, plannerBucketId } = await fixture(t);
  const taskArgs = { todoListId, todoTaskId };
  const stepArgs = { ...taskArgs, stepId };
  const targets = new Map<string, string>();
  async function verify(op: string, args: object, resource: { id: string }, path: string, select: string,
    method: "POST" | "PATCH" | "DELETE", body?: object, suffix = "") {
    const conditional = path.startsWith("/planner/") || method === "DELETE";
    const id = method === "POST" ? "newID" : resource.id;
    queue.push(current(resource), conditional ? new Response(null, { status: 204 }) :
      Response.json({ ...body, id }, { status: method === "POST" ? 201 : 200 }));
    const action = change(op, args);
    const review = await action.review();
    assert.ok(review.target && review.expiresAt);
    const target = targets.get(path);
    if (target) assert.equal(target, review.target);
    else targets.set(path, review.target);
    assert.equal(review.fields.some(field => field.label === "Concurrency"), !conditional);
    assert.doesNotMatch(JSON.stringify(review), /PRIVATE|ref_/);
    const wire = action.prepare(review, "synthetic");
    const result = await wire();
    assert.deepEqual(result, conditional ? { status: "Completed" } : { status: "Completed", id });
    assert.throws(() => action.prepare(review, "synthetic"));
    await assert.rejects(wire());
    assert.equal(calls.length, 2);
    const [read, write] = calls.splice(0);
    assert.ok(read && write);
    const url = "https://graph.microsoft.com/v1.0" + path;
    assert.equal(read.method, "GET");
    assert.equal(decodeURIComponent(read.url), url.replaceAll("%3D", "=") + "?$select=" + select);
    assert.equal(write.method, method);
    assert.equal(write.redirect, "manual");
    assert.equal(write.url, url + suffix);
    assert.equal(write.headers.get("If-Match"), conditional ? etag : null);
    assert.equal(await write.text(), body ? JSON.stringify(body) : "");
    assert.equal(queue.length, 0);
  }
  await verify("todo.renameList", { todoListId, displayName: "New" }, list, listPath, "id,displayName", "PATCH", { displayName: "New" });
  await verify("todo.createTask", { todoListId, title: "New" }, list, listPath, "id,displayName", "POST", { title: "New" }, "/tasks");
  await verify("todo.renameTask", { ...taskArgs, title: "New" }, todo, todoPath, "id,title", "PATCH", { title: "New" });
  await verify("todo.completeTask", taskArgs, todo, todoPath, "id,title,status", "PATCH", { status: "completed" });
  await verify("todo.deleteTask", taskArgs, todo, todoPath, "id,title", "DELETE");
  await verify("todo.addStep", { ...taskArgs, displayName: "New" }, todo, todoPath, "id,title", "POST", { displayName: "New" }, "/checklistItems");
  await verify("todo.renameStep", { ...stepArgs, displayName: "New" }, step, stepPath, "id,displayName", "PATCH", { displayName: "New" });
  await verify("todo.checkStep", { ...stepArgs, isChecked: true }, step, stepPath, "id,displayName,isChecked", "PATCH", { isChecked: true });
  await verify("todo.deleteStep", stepArgs, step, stepPath, "id,displayName", "DELETE");
  await verify("planner.renamePlan", { plannerPlanId, title: "New" }, plan, "/planner/plans/PlanA", "id,title", "PATCH", { title: "New" });
  await verify("planner.renameBucket", { plannerBucketId, name: "New" }, bucket, "/planner/buckets/BucketA", "id,name", "PATCH", { name: "New" });
  await verify("planner.renameTask", { plannerTaskId, title: "New" }, planner, plannerPath, "id,title", "PATCH", { title: "New" });
  await verify("planner.completeTask", { plannerTaskId }, planner, plannerPath, "id,title,percentComplete", "PATCH", { percentComplete: 100 });
  await verify("planner.deleteTask", { plannerTaskId }, planner, plannerPath, "id,title", "DELETE");
  assert.equal(new Set(targets.values()).size, 6);
});

test("a scope, a sibling right or an unrelated reference cannot authorize a change", async t => {
  const { change, calls, grant, reference, todoListId, todoTaskId, stepId, plannerTaskId } = await fixture(t);
  const other = await reference("todo.tasks", { todoListId }, { ...todo, id: "Other" });
  calls.length = 0;
  const args = { todoListId, todoTaskId };
  for (const key of ["planner.completeTask", "planner.deleteTask"]) {
    const rights = grant.rights.filter(r => r.id !== "tasks." + key);
    assert.ok(rights.some(right => right.scopes.includes("Tasks.ReadWrite")));
    assert.throws(() => change(key, { plannerTaskId }, { ...grant, rights }), { code: "unavailable" });
  }
  for (const input of [{ ...args, status: "completed" }, { ...args, title: "New" }, { ...args, todoTaskId: "raw" },
    { ...args, path: "/me" }, { ...args, account: "other" }]) {
    assert.throws(() => change("todo.completeTask", input), { code: "invalid_arguments" });
  }
  assert.throws(() => change("planner.completeTask", { plannerTaskId, percentComplete: 0 }), { code: "invalid_arguments" });
  assert.throws(() => change("planner.renameTask", { plannerTaskId, title: "New", assignments: {} }));
  await assert.rejects(change("todo.deleteStep", { ...args, todoTaskId: other, stepId }).review());
  await assert.rejects(change("planner.deleteTask", { plannerTaskId: todoTaskId }).review());
  const rights = grant.rights.filter(r => r.id !== "tasks.todo.lists");
  await assert.rejects(change("todo.checkStep", { ...args, stepId, isChecked: true }, { ...grant, rights }).review());
  assert.equal(calls.length, 0);
});

test("missing or stale versions, completed tasks and ambiguous receipts never cause a second write", async t => {
  const { calls, queue, change, todoListId, todoTaskId, stepId, plannerTaskId } = await fixture(t);
  queue.push(Response.json(step), current({ ...todo, status: "completed" }), current(planner));
  await assert.rejects(change("todo.deleteStep", { todoListId, todoTaskId, stepId }).review());
  await assert.rejects(change("todo.completeTask", { todoListId, todoTaskId }).review());
  const rename = change("planner.renameTask", { plannerTaskId, title: "New" });
  const approved = await rename.review();
  queue.push(Response.json({ ...planner, "@odata.etag": 'W/"v2"' }));
  await rename.review();
  assert.throws(() => rename.prepare(approved, "synthetic"));
  assert.ok(calls.every(call => call.method === "GET"));
  queue.push(current(planner), new Response(null, { status: 412 }));
  const remove = change("planner.deleteTask", { plannerTaskId });
  assert.deepEqual(await remove.prepare(await remove.review(), "synthetic")(), { status: "Rejected", conflict: true });
  queue.push(current(list));
  const create = change("todo.createTask", { todoListId, title: "New" });
  const send = create.prepare(await create.review(), "synthetic");
  assert.deepEqual(await send(), { status: "Unknown" });
  await assert.rejects(send());
  assert.deepEqual(calls.filter(call => call.method !== "GET").map(call => call.method), ["DELETE", "POST"]);
});

test("posting a Planner comment requires its own right and a current task review", async t => {
  const { calls, queue, change, grant, plannerTaskId, todoTaskId } = await fixture(t);
  const op = "planner.postComment";
  const content = "I checked the estimates.";
  const args = { plannerTaskId, content };
  const rights = grant.rights.filter(right => right.id !== "tasks." + op);
  assert.ok(rights.some(right => right.id === "tasks.planner.renameTask" && right.scopes.includes("Tasks.ReadWrite")));
  assert.throws(() => change(op, args, { ...grant, rights }), { code: "unavailable" });
  for (const value of ["<b>Hello</b>", "a&amp;b", "@team", "a.test", "https://a.test", "a\nb", "a".repeat(1025)]) {
    assert.throws(() => change(op, { ...args, content: value }), { code: "invalid_arguments" });
  }
  assert.throws(() => change(op, { ...args, plannerTaskId: planner.id }));
  assert.throws(() => change(op, { ...args, mentions: [] }));
  await assert.rejects(change(op, { ...args, plannerTaskId: todoTaskId }).review());
  assert.equal(calls.length, 0);
  queue.push(current(planner), current({ ...planner, title: "Different" }));
  const stale = change(op, args);
  const prior = await stale.review();
  await stale.review();
  assert.throws(() => stale.prepare(prior, "synthetic"));
  assert.ok(calls.splice(0).every(call => call.method === "GET"));

  const receipt = { id: "newComment", parentEntityId: planner.id, content, mentions: [] };
  for (const response of [receipt, { ...receipt, parentEntityId: "other" }, { ...receipt, mentions: [{}] },
    { ...receipt, content: "Other" }, undefined]) {
    queue.push(current(planner));
    if (response) queue.push(Response.json(response, { status: 201 }));
    const action = change(op, args);
    const review = await action.review();
    assert.deepEqual(review.fields.map(field => field.label), ["plannerTaskId", "Current title", "New content", "Concurrency"]);
    assert.equal(review.fields[2]?.value, JSON.stringify(content));
    const send = action.prepare(review, "synthetic");
    assert.deepEqual(await send(), response === receipt ? { status: "Completed", id: receipt.id } : { status: "Unknown" });
    assert.throws(() => action.prepare(review, "synthetic"));
    await assert.rejects(send());
    assert.equal(calls.length, 2);
    const [get, post] = calls.splice(0);
    assert.ok(get && post);
    const task = "https://graph.microsoft.com/beta" + plannerPath;
    assert.equal(decodeURIComponent(get.url), task + "?$select=id,title");
    assert.equal(get.method, "GET");
    assert.equal(post.url, task + "/messages");
    assert.equal(post.method, "POST");
    assert.equal(post.redirect, "manual");
    assert.equal(post.headers.get("If-Match"), null);
    assert.equal(await post.text(), JSON.stringify({ content }));
  }
});

test("personal list creation has a fixed destination, one field and one attempt", async t => {
  const { change, grant, calls, queue, todoListId } = await fixture(t);
  const op = "todo.createList";
  const args = { displayName: "Planning" };
  const rights = grant.rights.filter(r => r.id !== "tasks." + op);
  assert.throws(() => change(op, args, { ...grant, rights }), { code: "unavailable" });
  for (const extra of [{ todoListId }, { isShared: true }, { account: "other" }, { path: "/other" }]) {
    assert.throws(() => change(op, { ...args, ...extra }), { code: "invalid_arguments" });
  }
  for (const displayName of ["Planning", "Different"]) {
    const action = change(op, args);
    const review = await action.review();
    assert.deepEqual(review.fields, [{ label: "Destination", value: "/me/todo/lists" },
      { label: "New displayName", value: JSON.stringify(args.displayName) }]);
    assert.equal(calls.length, 0);
    queue.push(Response.json({ id: "newList", displayName }, { status: 201 }));
    const send = action.prepare(review, "synthetic");
    assert.deepEqual(await send(), displayName === args.displayName ? { status: "Completed", id: "newList" } : { status: "Unknown" });
    await assert.rejects(send());
    assert.equal(calls.length, 1);
    const [request] = calls.splice(0);
    assert.ok(request);
    assert.equal(request.method, "POST");
    assert.equal(request.url, "https://graph.microsoft.com/v1.0/me/todo/lists");
    assert.deepEqual(await request.json(), args);
  }
});

test("new Planner tasks and buckets use only a reviewed plan and check the receipt parent", async t => {
  const { change, grant, calls, queue, plannerPlanId, plannerTaskId } = await fixture(t);
  for (const bucket of [false, true]) {
    const op = bucket ? "planner.createBucket" : "planner.createTask";
    const field = bucket ? { name: "Estimates" } : { title: "Check estimates" };
    const args = { plannerPlanId, ...field };
    const rights = grant.rights.filter(r => r.id !== "tasks." + op);
    assert.throws(() => change(op, args, { ...grant, rights }), { code: "unavailable" });
    for (const extra of [{ planId: "Other" }, { bucketId: "Other" }, { plannerPlanId: plan.id }, { orderHint: " !" }, { assignments: {} }]) {
      assert.throws(() => change(op, { ...args, ...extra }), { code: "invalid_arguments" });
    }
    await assert.rejects(change(op, { ...args, plannerPlanId: plannerTaskId }).review());
    assert.equal(calls.length, 0);
    for (const planId of [plan.id, "Other"]) {
      queue.push(current(plan), Response.json({ id: "newItem", planId, ...field }, { status: 201 }));
      const action = change(op, args);
      const review = await action.review();
      assert.deepEqual(review.fields.map(f => f.label), ["plannerPlanId", "Current title",
        ...(bucket ? ["New name", "New orderHint"] : ["New title"]), "Concurrency"]);
      const send = action.prepare(review, "synthetic");
      assert.deepEqual(await send(), planId === plan.id ? { status: "Completed", id: "newItem" } : { status: "Unknown" });
      await assert.rejects(send());
      assert.equal(calls.length, 2);
      const [get, post] = calls.splice(0);
      assert.ok(get && post);
      const root = "https://graph.microsoft.com/v1.0/planner/";
      assert.equal(decodeURIComponent(get.url), root + "plans/" + plan.id + "?$select=id,title");
      assert.equal(get.method, "GET");
      assert.equal(post.url, root + (bucket ? "buckets" : "tasks"));
      assert.equal(post.method, "POST");
      assert.deepEqual(await post.json(), { planId: plan.id, ...field, ...(bucket && { orderHint: " !" }) });
    }
  }
});

test("Planner checklist creation uses the details ETag and inserts exactly one unchecked step", async t => {
  const { change, grant, calls, queue, plannerTaskId, stepId } = await fixture(t);
  const op = "planner.addStep";
  const args = { plannerTaskId, title: "Confirm estimates" };
  const rights = grant.rights.filter(r => r.id !== "tasks." + op);
  assert.throws(() => change(op, args, { ...grant, rights }), { code: "unavailable" });
  for (const extra of [{ checklist: {} }, { plannerTaskId: planner.id }, { isChecked: true }, { id: "chosen" }, { orderHint: " !" }]) {
    assert.throws(() => change(op, { ...args, ...extra }), { code: "invalid_arguments" });
  }
  await assert.rejects(change(op, { ...args, plannerTaskId: stepId }).review());
  assert.equal(calls.length, 0);
  const existing = "00000000-0000-4000-8000-000000000001";
  const details = { id: planner.id, checklist: { [existing]: { title: "PRIVATE", isChecked: true } },
    description: "PRIVATE", references: { PRIVATE: {} } };
  const tag = 'W/"details"';
  const version = (item = details) => Response.json({ ...item, "@odata.etag": tag });
  for (const invalid of [Response.json(details), version({ ...details, id: "Other" })]) {
    queue.push(current(planner), invalid);
    await assert.rejects(change(op, args).review());
  }
  const stale = change(op, args);
  queue.push(current(planner), version(), current(planner), current(details));
  const approved = await stale.review();
  await stale.review();
  assert.throws(() => stale.prepare(approved, "synthetic"));
  assert.ok(calls.splice(0).every(request => request.method === "GET"));

  for (const status of [204, 412, undefined]) {
    queue.push(current(planner), version());
    if (status) queue.push(new Response(null, { status }));
    const action = change(op, args);
    const review = await action.review();
    assert.deepEqual(review.fields.map(f => f.label), ["plannerTaskId", "Current title", "New checklist title", "New isChecked"]);
    assert.doesNotMatch(JSON.stringify(review.fields), /PRIVATE|ref_/);
    const send = action.prepare(review, "synthetic");
    assert.deepEqual(await send(), status === 204 ? { status: "Completed" } :
      status === 412 ? { status: "Rejected", conflict: true } : { status: "Unknown" });
    await assert.rejects(send());
    assert.throws(() => action.prepare(review, "synthetic"));
    assert.equal(calls.length, 3);
    const [task, detail, patch] = calls.splice(0);
    assert.ok(task && detail && patch);
    const root = "https://graph.microsoft.com/v1.0" + plannerPath;
    assert.equal(new URL(task.url).pathname, new URL(root).pathname);
    assert.equal(new URL(detail.url).pathname, new URL(root + "/details").pathname);
    assert.equal(task.method, "GET");
    assert.equal(detail.method, "GET");
    assert.equal(patch.method, "PATCH");
    assert.equal(patch.url, root + "/details");
    assert.equal(patch.headers.get("If-Match"), tag);
    const body = await patch.json() as { checklist: Record<string, unknown> };
    const [key] = Object.keys(body.checklist);
    assert.ok(key && key !== existing);
    assert.match(key, /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/);
    assert.deepEqual(body, { checklist: { [key]: {
      "@odata.type": "microsoft.graph.plannerChecklistItem", title: args.title, isChecked: false,
    } } });
  }
});
