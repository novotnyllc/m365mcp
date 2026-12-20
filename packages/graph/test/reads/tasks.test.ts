import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { attachmentText, heldTaskReads, membershipPlans, plannerRequirements, personalActivity, reads } from "../../src/reads/tasks.ts";
import { search } from "../../src/search.ts";
import { taskSelfSpecs } from "../../src/task-self.ts";
import { defineRead, type ReadSpec } from "../../src/contracts.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { reads as teams } from "../../src/reads/teams.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const contracts = [...reads, ...heldTaskReads, attachmentText, plannerRequirements, personalActivity, groupMembership, membershipPlans,
    ...teams.filter(t => ["teams.joined", "teams.channels", "teams.primaryChannel"].includes(t.right.id))];
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value) {
      const key = String(records.size).padStart(24, "0");
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, contracts);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "line", generation: 1, revision: 1,
    rev: "rev", policyVersion: "policy", rights: contracts.map(read => read.right), recheck() {},
    dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let response: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const body = typeof response === "function" ? response(request) : response;
    return body instanceof Response ? body : Response.json(body);
  });
  async function read(op: string, args: object, path: string, row: object, select?: string, single = false) {
    const injected = { content: "PRIVATE", ...row, body: "PRIVATE", createdBy: { id: "PRIVATE" },
      "@odata.id": "PRIVATE", webUrl: "PRIVATE", notes: "PRIVATE", assignments: { PRIVATE: {} } };
    response = single ? injected : { value: [injected] };
    const before = calls.length;
    const page = await reader.read(grant, "tasks." + op, args);
    assert.equal(calls.length, before + 1);
    const request = calls[before];
    assert.ok(request);
    assert.equal(request.method, "GET");
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path);
    const expected = select ? select.split(",").sort().join(",") : undefined;
    const actual = url.searchParams.get("$select")?.split(",").sort().join(",");
    assert.equal(actual, expected);
    assert.equal(url.searchParams.get("$top"), select && !single ? "5" : null);
    assert.equal(url.searchParams.size, select ? single ? 1 : 2 : 0);
    assert.doesNotMatch(JSON.stringify(page), /PRIVATE/);
    return page;
  }
  return { grant, reader, calls, read, records, respond(value: unknown) { response = value; } };
}

function ref(page: Page) {
  const id = page.items[0]?.id;
  assert.ok(typeof id === "string");
  assert.match(id, /^ref_/);
  return id;
}

const list = { id: "ListA=", displayName: "Shared list", isOwner: false, isShared: true, wellknownListName: "none" };
const listFields = "id,displayName,isOwner,isShared,wellknownListName";
const todo = { id: "TaskA=", title: "Draft", status: "notStarted", importance: "high", dueDateTime: null };
const todoFields = "id,title,status,importance,dueDateTime";
const assigned = { id: "Task012345678901234567890123", title: "Review", percentComplete: 0, dueDateTime: "2030-02-01T00:00:00Z" };
const taskFields = "id,title,percentComplete,dueDateTime";
const plan = { id: "Plan012345678901234567890123", title: "Roadmap", createdDateTime: null };
const bucket = { id: "Bucket0123456789012345678901", name: "Next", planId: plan.id };

test("To Do attachment content requires the exact reviewed text and reference policy", () => {
  assert.ok(evidenceReads.includes(attachmentText));
  assert.ok(extraReads.includes(attachmentText));
  const t = attachmentText.transport;
  const { args, ids, consumes } = JSON.parse(t.preconditions);
  const spec: ReadSpec = {
    ...t, version: "v1.0", method: "GET", paging: "single", effect: "read", op: t.id, revision: "1",
    args, ids, consumes, fields: { text: "string" }, binary: "todoText", topic: "tasks.todo", source: "To Do",
    terms: "text", label: { en: "Text", es: "Texto", ja: "テキスト" }, description: "Read text.",
    example: { todoListId: "list", todoTaskId: "task", attachmentId: "attachment" },
  };
  assert.deepEqual(defineRead(spec).transport, t);
  for (const override of [
    { op: "tasks.todo.attachment" }, { path: t.path.replace("/me/", "/users/") }, { scope: "Tasks.ReadWrite" },
    { fields: { base64: "string" } }, { binary: undefined }, { binary: "photo" }, { version: "beta" },
    { consumes: { ...consumes, attachmentId: { ...consumes.attachmentId, parents: ["todoTaskId"] } } },
    { consumes: { ...consumes, todoListId: { ...consumes.todoListId, from: ["tasks.planner.plans"] } } },
  ] as const) assert.throws(() => defineRead({ ...spec, ...override }));
});

test("To Do reads one complete plain text attachment with no link handling or direct ID input", async t => {
  const { grant, reader, calls, read, respond, records } = fixture(t);
  const op = attachmentText.right.id;
  const todoListId = ref(await read("todo.lists", {}, "v1.0/me/todo/lists", list, listFields));
  const path = "v1.0/me/todo/lists/ListA%3D/tasks";
  const todoTaskId = ref(await read("todo.tasks", { todoListId }, path, todo, todoFields));
  const attachments = path + "/TaskA%3D/attachments";
  const file = { id: "FileA=", name: "note.txt", size: 4096, contentType: "text/plain" };
  const attachmentId = ref(await read("todo.attachments", { todoListId, todoTaskId }, attachments, file, "id,name,size,contentType"));
  const args = { todoListId, todoTaskId, attachmentId };
  const text = "é".repeat(2048);
  respond(new Response(text, { headers: { "content-type": "text/plain; charset=utf-8", "content-length": "4096" } }));
  assert.deepEqual((await reader.read(grant, op, args)).items, [{ text }]);
  assert.ok(![...records.values()].some(s => s.includes(text)));
  const request = calls.at(-1);
  assert.ok(request);
  assert.equal(request.url, "https://graph.microsoft.com/" + attachments + "/FileA%3D/$value");
  assert.equal(request.method, "GET");
  assert.equal(request.headers.get("accept"), "text/plain");
  assert.equal(request.headers.get("range"), null);
  assert.equal(request.body, null);
  assert.equal(request.redirect, "manual");
  for (const response of [
    new Response(text + "x"), new Response("small", { headers: { "content-length": "4097" } }),
  ]) {
    respond(response);
    await assert.rejects(reader.read(grant, op, args), { code: "too_large" });
  }
  for (const response of [
    new Response("part", { status: 206 }), new Response("part", { headers: { "content-range": "bytes 0-3/10" } }),
    new Response("mismatch", { headers: { "content-length": "33" } }),
    new Response(null, { status: 302, headers: { location: "https://example.invalid/" } }),
    new Response(Uint8Array.of(0xff), { headers: { "content-type": "text/plain" } }),
    ...["text/html", "application/octet-stream", "text/plain; charset=utf-16"].map(type =>
      new Response("text", { headers: { "content-type": type } })),
    ...["<b>text</b>", "https://example.invalid/?sig=hidden", "http%253A%252F%252Fexample.invalid", "www.example.invalid",
      "ＨＴＴＰＳ：／／example.invalid", "x\u202ey", "a\u0000b", " "].map(value => new Response(value)),
  ]) {
    const before = calls.length;
    respond(response);
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    assert.equal(calls.length, before + 1);
  }
  const second = ref(await read("todo.tasks", { todoListId }, path, { ...todo, id: "TaskB" }, todoFields));
  const otherList = ref(await read("todo.lists", {}, "v1.0/me/todo/lists", { ...list, id: "ListB" }, listFields));
  const before = calls.length;
  for (const override of [{ attachmentId: file.id }, { attachmentId: todoTaskId }, { todoTaskId: second }, { todoListId: otherList },
    { url: "https://example.invalid/" }, { offset: 0 }, { cursor: "other" }]) {
    await assert.rejects(reader.read(grant, op, { ...args, ...override }));
  }
  for (const revoked of [op, "tasks.todo.lists", "tasks.todo.tasks", "tasks.todo.attachments"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== revoked) }, op, args));
  }
  await assert.rejects(reader.read({ ...grant, identity: { ...grant.identity, oid: "other" } }, op, args));
  assert.equal(calls.length, before);
});

test("To Do exposes shared list flags and binds the task to its original list", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const page = await read("todo.lists", {}, "v1.0/me/todo/lists", list, listFields);
  const todoListId = ref(page);
  assert.deepEqual(page.items, [{ ...list, id: todoListId }]);
  const path = "v1.0/me/todo/lists/ListA%3D";
  await read("todo.list", { todoListId }, path, list, listFields, true);
  const tasks = await read("todo.tasks", { todoListId }, path + "/tasks", todo, todoFields);
  const args = { todoListId, todoTaskId: ref(tasks) };
  const item = path + "/tasks/TaskA%3D";
  const due = { dateTime: "2030-02-01T12:00:00", timeZone: "UTC" };
  const detail = { ...todo, dueDateTime: { ...due, extra: "PRIVATE" }, startDateTime: null, completedDateTime: null, isReminderOn: true };
  const result = await read("todo.task", args, item, detail, todoFields + ",startDateTime,completedDateTime,isReminderOn", true);
  assert.equal(result.items[0]?.id, args.todoTaskId);
  assert.deepEqual(result.items[0]?.dueDateTime, due);
  const step = { id: "StepA", displayName: "Outline", isChecked: true };
  const checklist = await read("todo.checklist", args, item + "/checklistItems", step);
  assert.deepEqual(checklist.items, [{ ...step, id: ref(checklist) }]);
  const timing = { createdDateTime: "2026-01-01T08:00:00Z", checkedDateTime: "2026-01-02T09:00:00Z" };
  const selected = await read("todo.step", { ...args, stepId: ref(checklist) }, item + "/checklistItems/StepA",
    { ...step, ...timing }, "id,displayName,isChecked,createdDateTime,checkedDateTime", true);
  assert.deepEqual(selected.items, [{ ...step, id: ref(checklist), ...timing }]);
  respond({ value: Array(11).fill(step) });
  await assert.rejects(reader.read(grant, "tasks.todo.checklist", args), { code: "too_large" });
  const link = { displayName: "Brief", applicationName: "Docs" };
  const refs = await read("todo.references", args, item + "/linkedResources", { ...link, id: "LinkA", externalId: "PRIVATE" },
    "id,displayName,applicationName");
  const referenceId = ref(refs);
  assert.deepEqual(refs.items, [{ ...link, id: referenceId }]);
  const linked = await read("todo.reference", { ...args, referenceId }, item + "/linkedResources/LinkA",
    { ...link, id: "LinkA", externalId: "PRIVATE" }, "id,displayName,applicationName", true);
  assert.deepEqual(linked.items, refs.items);
  const file = { name: "brief.pdf", size: 34, contentType: "application/pdf" };
  const files = await read("todo.attachments", args, item + "/attachments", { ...file, id: "FileA", contentBytes: "PRIVATE" },
    "id,name,size,contentType");
  const attachmentId = ref(files);
  assert.deepEqual(files.items, [{ ...file, id: attachmentId }]);
  const detailFile = await read("todo.attachment", { ...args, attachmentId }, item + "/attachments/FileA",
    { ...file, id: "FileA", lastModifiedDateTime: null, contentBytes: "PRIVATE" }, "id,name,size,contentType,lastModifiedDateTime", true);
  assert.deepEqual(detailFile.items, [{ ...file, id: attachmentId, lastModifiedDateTime: null }]);
  const another = ref(await read("todo.tasks", { todoListId }, path + "/tasks", { ...todo, id: "TaskB" }, todoFields));
  const count = calls.length;
  await assert.rejects(reader.read(grant, "tasks.todo.attachment", { ...args, attachmentId: referenceId }));
  await assert.rejects(reader.read(grant, "tasks.todo.step", { ...args, stepId: ref(checklist), todoTaskId: another }));
  await assert.rejects(reader.read(grant, "tasks.todo.reference", { ...args, referenceId, todoTaskId: another }));
  await assert.rejects(reader.read(grant, "tasks.todo.attachment", { ...args, attachmentId, todoTaskId: another }));
  assert.equal(calls.length, count);
  const other = ref(await read("todo.lists", {}, "v1.0/me/todo/lists", { ...list, id: "ListB" }, listFields));
  const before = calls.length;
  for (const invalid of [{ ...args, todoListId: other }, { ...args, todoTaskId: todo.id },
    { ...args, account: "another" }, { ...args, limit: 2 }]) {
    await assert.rejects(reader.read(grant, "tasks.todo.checklist", invalid));
  }
  assert.equal(calls.length, before);
});

test("ordinary and account To Do list and detail reads filter both reference labels identically", async t => {
  const { grant, read } = fixture(t);
  grant.identity = { tid: team.id, oid: unifiedPlan.id };
  const fields = "id,displayName,applicationName";
  for (const [prefix, root] of [["todo.", "v1.0/me"], ["todo.self.", "v1.0/users/" + grant.identity.oid]] as const) {
    const lists = root + "/todo/lists";
    const todoListId = ref(await read(prefix + "lists", {}, lists, list, listFields));
    const tasks = lists + "/ListA%3D/tasks";
    const todoTaskId = ref(await read(prefix + "tasks", { todoListId }, tasks, todo, todoFields));
    const links = tasks + "/TaskA%3D/linkedResources";
    const args = { todoListId, todoTaskId };
    for (const [label, expected] of [
      ["Résumé — 設計 (2)", "Résumé — 設計 (2)"], ["A".repeat(4096), "A".repeat(4096)],
      [null, null], ["", null], ["https://PRIVATE.invalid/?item=x", null], ["PRIVATE.invalid", null],
      ["ＰＲＩＶＡＴＥ．ｉｎｖａｌｉｄ", null], ["PRIVATE%3A%2F%2Fhost", null], ["<b>PRIVATE</b>", null],
      ["&lt;PRIVATE&gt;", null], ["PRIVATE@example.invalid", null], ["PRIV\u200bate", null],
    ] as const) {
      const safe = "Design notes";
      const row = { id: "LinkA", externalId: "PRIVATE", webUrl: "https://PRIVATE.invalid" };
      for (const key of ["displayName", "applicationName"]) {
        const data = { ...row, displayName: safe, applicationName: safe, [key]: label };
        const page = await read(prefix + "references", args, links, data, fields);
        const referenceId = ref(page);
        assert.deepEqual(page.items, [{ id: referenceId, displayName: safe, applicationName: safe, [key]: expected }]);
        const detail = await read(prefix + "reference", { ...args, referenceId }, links + "/LinkA", data, fields, true);
        assert.deepEqual(detail.items, page.items);
      }
    }
    for (const invalid of ["A".repeat(4097), 123]) {
      await assert.rejects(read(prefix + "references", args, links,
        { id: "LinkA", displayName: invalid, applicationName: "Docs" }, fields), { code: "provider_error" });
    }
  }
});

test("search matches only projected To Do labels and rejects stale reference rights before reading", async t => {
  const { grant, reader, read, respond, calls } = fixture(t);
  const todoListId = ref(await read("todo.lists", {}, "v1.0/me/todo/lists", list, listFields));
  const todoTaskId = ref(await read("todo.tasks", { todoListId }, "v1.0/me/todo/lists/ListA%3D/tasks", todo, todoFields));
  const op = "tasks.todo.references";
  const args = { todoListId, todoTaskId };
  const request = { query: "project", limit: 5, sources: [{ op, args }] };
  const store = { async get() { throw Error("unexpected cursor"); }, async put() { throw Error("unexpected cursor"); } };
  respond({ value: [
    { id: "A", displayName: "https://project.invalid", applicationName: "Docs" },
    { id: "B", displayName: "<b>Project</b>", applicationName: "Docs" },
    { id: "C", displayName: "Project notes", applicationName: "https://PRIVATE.invalid" },
    { id: "D", displayName: "Notes", applicationName: "Project" },
  ] });
  const page = await search(grant, reader, reads, store, request);
  assert.equal(page.complete, true);
  assert.deepEqual(page.items.map(item => item.title), ["Project notes"]);
  const referenceId = page.items[0]?.id;
  assert.match(String(referenceId), /^ref_/);
  respond({ id: "C", displayName: "https://project.invalid", applicationName: "<b>Project</b>" });
  const detail = await reader.read(grant, "tasks.todo.reference", { ...args, referenceId });
  assert.deepEqual(detail.items, [{ id: referenceId, displayName: null, applicationName: null }]);
  const stale = { ...grant, rights: grant.rights.map(r => r.id === op ? { ...r, revision: "2" } : r) };
  const before = calls.length;
  await assert.rejects(search(stale, reader, reads, store, request), { code: "unavailable" });
  assert.equal(calls.length, before);
});

test("My Day includes selected future work and cannot substitute for a To Do reference", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const myDay = await read("planner.myDay", {}, "beta/me/planner/myDayTasks",
    { ...assigned, isOnMyDay: true }, taskFields + ",isOnMyDay");
  const args = { plannerTaskId: ref(myDay) };
  assert.deepEqual(myDay.items, [{ ...assigned, id: args.plannerTaskId, isOnMyDay: true }]);
  const comments = { messageType: "richTextHtml", createdDateTime: "2026-01-01T00:00:00Z" };
  const activity = await read("planner.comments", args, "beta/planner/tasks/" + assigned.id + "/messages",
    { ...comments, parentEntityId: assigned.id, deletedTime: null, content: "<b>Reviewed</b>" });
  assert.deepEqual(activity.items, [{ ...comments, deletedTime: null, text: "Reviewed" }]);
  const next = "https://graph.microsoft.com/beta/planner/tasks/" + assigned.id + "/messages?$skipToken=abc";
  respond({ value: [], "@odata.nextLink": next });
  const first = await reader.read(grant, "tasks.planner.comments", args);
  assert.ok(first.cursor);
  respond({ value: [] });
  await reader.read(grant, "tasks.planner.comments", args, first.cursor);
  assert.equal(calls.at(-1)?.url, next);
  respond({ value: [], "@odata.nextLink": next.replace("$skipToken=abc", "$skip=1") });
  await assert.rejects(reader.read(grant, "tasks.planner.comments", args), { code: "provider_error" });
  respond({ value: [{ ...comments, parentEntityId: "Other" }] });
  await assert.rejects(reader.read(grant, "tasks.planner.comments", args), { code: "provider_error" });
  const signedIn = await read("planner.assigned", {}, "v1.0/me/planner/tasks", assigned, taskFields);
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.todo.tasks", { todoListId: ref(signedIn) }));
  await assert.rejects(reader.read(grant, "tasks.planner.comments", { plannerTaskId: assigned.id }));
  await assert.rejects(reader.read({ ...grant, lineage: "other" }, "tasks.planner.comments", args),
    { code: "invalid_arguments" });
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id.startsWith("tasks.todo.")) },
    "tasks.planner.myDay", {}), { code: "unavailable" });
  assert.equal(calls.length, before);
});

test("Planner verifies plan and bucket membership and keeps history distinct from current tasks", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const plannerPlanId = ref(await read("planner.plans", {}, "v1.0/me/planner/plans", plan, "id,title,createdDateTime"));
  const args = { plannerPlanId };
  const path = "/planner/plans/" + plan.id;
  const goals = { displayName: "Launch", status: "onTrack", priority: 1, startDate: null, finishDate: null };
  const goalPage = await read("planner.goals", args, "beta" + path + "/goals", { ...goals, id: "GoalA", planId: plan.id },
    "id,displayName,status,priority,startDate,finishDate,planId");
  const plannerGoalId = ref(goalPage);
  assert.deepEqual(goalPage.items, [{ ...goals, id: plannerGoalId }]);
  const currentGoal = await read("planner.goal", { plannerGoalId }, "beta/planner/goals/GoalA",
    { ...goals, id: "GoalA", planId: plan.id }, "id,displayName,status,priority,startDate,finishDate", true);
  assert.deepEqual(currentGoal.items, goalPage.items);
  respond({ ...goals, id: "Other" });
  await assert.rejects(reader.read(grant, "tasks.planner.goal", { plannerGoalId }), { code: "provider_error" });
  const callCount = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.goal", { plannerGoalId: "GoalA" }));
  await assert.rejects(reader.read(grant, "tasks.planner.goal", { plannerGoalId: plannerPlanId }));
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "tasks.planner.plans") },
    "tasks.planner.goal", { plannerGoalId }));
  assert.equal(calls.length, callCount);
  const event = { entityType: "task", eventType: "updated", occurredDateTime: "2026-01-12T14:16:26Z" };
  const snapshot = { title: "First", priority: 3, percentComplete: 0 };
  const actor = { user: { displayName: "Reviewer" } };
  const history = await read("planner.history", args, "beta" + path + "/historyItems",
    { ...event, planId: plan.id, oldData: null, newData: { ...snapshot, bucketId: "PRIVATE", details: "PRIVATE" },
      actor: { user: { ...actor.user, id: "PRIVATE" } } });
  assert.deepEqual(history.items, [{ ...event, oldData: null, newData: snapshot, actor }]);
  respond({ value: [{ ...event, planId: "Other" }] });
  await assert.rejects(reader.read(grant, "tasks.planner.history", args), { code: "provider_error" });
  await read("planner.planTasks", args, "v1.0" + path + "/tasks", { ...assigned, planId: plan.id }, taskFields + ",planId");
  const plannerBucketId = ref(await read("planner.buckets", args, "v1.0" + path + "/buckets", bucket, "name,id,planId"));
  const current = await read("planner.bucket", { plannerBucketId }, "v1.0/planner/buckets/" + bucket.id,
    bucket, "id,name", true);
  assert.deepEqual(current.items, [{ id: plannerBucketId, name: bucket.name }]);
  const tasks = await read("planner.bucketTasks", { plannerBucketId }, "v1.0/planner/buckets/" + bucket.id + "/tasks",
    { ...assigned, bucketId: bucket.id }, taskFields + ",bucketId");
  const plannerTaskId = ref(tasks);
  const detail = { ...assigned, priority: 3, completedDateTime: null, checklistItemCount: 4, activeChecklistItemCount: 1,
    referenceCount: 1, hasDescription: true };
  const result = await read("planner.task", { plannerTaskId }, "v1.0/planner/tasks/" + assigned.id, detail,
    taskFields + ",priority,completedDateTime,checklistItemCount,activeChecklistItemCount,referenceCount,hasDescription", true);
  assert.equal(result.items[0]?.id, plannerTaskId);
  assert.equal(result.items[0]?.activeChecklistItemCount, 1);
  const details = { id: assigned.id, description: "Check the brief",
    checklist: { "00000000-0000-4000-8000-000000000001": { title: "Review", isChecked: false, actor: "PRIVATE" } },
    references: { "https%3A//PRIVATE": { type: "Other", alias: "Brief" } } };
  const page = await read("planner.details", { plannerTaskId }, "v1.0/planner/tasks/" + assigned.id + "/details", details, undefined, true);
  assert.deepEqual(page.items, [{ description: details.description, checklist: [{ title: "Review", isChecked: false }],
    references: [{ type: "Other", alias: "Brief" }] }]);
  respond({ ...details, id: "Other" });
  await assert.rejects(reader.read(grant, "tasks.planner.details", { plannerTaskId }), { code: "provider_error" });
  respond({ value: [{ ...bucket, planId: "Other" }] });
  await assert.rejects(reader.read(grant, "tasks.planner.buckets", args), { code: "provider_error" });
  const before = calls.length;
  const revoked = { ...grant, rights: grant.rights.filter(r => r.id !== "tasks.planner.plans") };
  await assert.rejects(reader.read(revoked, "tasks.planner.task", { plannerTaskId }));
  assert.equal(calls.length, before);
});

test("recent and favorite plans cannot supply targets and category labels omit sharing keys", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  for (const [op, suffix] of [["favorites", "favoritePlans"], ["recentPlans", "recentPlans"]]) {
    const page = await read("planner." + op, {}, "beta/me/planner/" + suffix, plan, "title,createdDateTime");
    assert.deepEqual(page.items, [{ title: plan.title, createdDateTime: null }]);
  }
  const plannerPlanId = ref(await read("planner.plans", {}, "v1.0/me/planner/plans", plan, "id,title,createdDateTime"));
  const args = { plannerPlanId };
  const path = "v1.0/planner/plans/" + plan.id;
  const current = await read("planner.plan", args, path, plan, "id,title,createdDateTime", true);
  assert.equal(current.items[0]?.id, plannerPlanId);
  const categoryDescriptions = { category1: "Now", category25: null };
  const row = { id: plan.id, categoryDescriptions: { ...categoryDescriptions, category26: "PRIVATE" }, sharedWith: { PRIVATE: true } };
  const labels = await read("planner.labels", args, path + "/details", row, "id,categoryDescriptions", true);
  assert.deepEqual(labels.items, [{ categoryDescriptions }]);
  respond({ ...row, id: "Other" });
  await assert.rejects(reader.read(grant, "tasks.planner.labels", args), { code: "provider_error" });
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.plan", { plannerPlanId: plan.id }));
  assert.equal(calls.length, before);
});

test("Planner requirements use the beta task details route with an independent read on a sealed Basic task", async t => {
  assert.ok(evidenceReads.includes(plannerRequirements));
  assert.ok(extraReads.includes(plannerRequirements));
  const { grant, reader, calls, read, respond } = fixture(t);
  const op = plannerRequirements.right.id;
  const page = await read("planner.assigned", {}, "v1.0/me/planner/tasks", assigned, taskFields);
  const args = { plannerTaskId: ref(page) };
  const id = "00000000-0000-4000-8000-00000000000a";
  const modified = "2026-01-01T08:00:00Z";
  const row = {
    id: assigned.id, description: "PRIVATE", approvalAttachment: "PRIVATE", previewType: "PRIVATE",
    completionRequirements: { approvalRequirement: { isApprovalRequired: true }, formsRequirement: { requiredForms: ["PRIVATE"] },
      checklistRequirement: { requiredChecklistItemIds: [id.toUpperCase()] } },
    checklist: { [id]: { title: "Review", isChecked: false, lastModifiedDateTime: modified, orderHint: "PRIVATE", lastModifiedBy: "PRIVATE" } },
    references: { "https%3A//PRIVATE": { alias: "Brief", type: "Other", lastModifiedDateTime: modified, previewPriority: "PRIVATE" } },
  };
  const result = await read("planner.requirements", args, "beta/planner/tasks/" + assigned.id + "/details", row, undefined, true);
  assert.deepEqual(result.items, [{ approvalRequired: true,
    checklist: [{ title: "Review", required: true, isChecked: false, lastModifiedDateTime: modified }],
    references: [{ alias: "Brief", type: "Other", lastModifiedDateTime: modified }],
  }]);
  respond({ ...row, id: "Other" });
  await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  const before = calls.length;
  for (const revoked of ["tasks.planner.assigned", op]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== revoked) }, op, args));
  }
  await assert.rejects(reader.read(grant, op, { plannerTaskId: assigned.id }));
  await assert.rejects(reader.read(grant, op, { ...args, id: assigned.id }));
  assert.equal(calls.length, before);
});

test("Planner requirements reject source, scope, consumer and projection changes", () => {
  const t = plannerRequirements.transport;
  const { args, ids, consumes } = JSON.parse(t.preconditions);
  const spec: ReadSpec = {
    ...t, version: "beta", method: "GET", paging: "single", effect: "read", op: t.id, revision: "1", skipSelect: true,
    args, ids, consumes, fields: JSON.parse(t.projection), taskData: "requirements", topic: "tasks.planner", source: "Planner",
    matchArgs: { id: "plannerTaskId" }, terms: "requirements", label: { en: "Task", es: "Tarea", ja: "タスク" },
    description: "Read requirements.", example: { plannerTaskId: "task" },
  };
  assert.deepEqual(defineRead(spec).transport, t);
  for (const override of [
    { op: "tasks.planner.details" }, { scope: "Tasks.ReadWrite" }, { fields: { notes: "string" } },
    { taskData: undefined }, { version: "v1.0" }, { matchArgs: undefined }, { skipSelect: undefined },
    { consumes: { plannerTaskId: { ...consumes.plannerTaskId, from: ["tasks.planner.unifiedTasks"] } } },
  ] as const) assert.throws(() => defineRead({ ...spec, ...override }));
});

test("assignment changes bind state to the exact route and never confer task authority", async t => {
  const { grant, reader, calls, respond } = fixture(t);
  const op = "tasks.planner.assignedDelta";
  const root = "https://graph.microsoft.com/beta/me/planner/tasks/delta";
  const state = root + "?%24expand=details&%24deltatoken=0%257e00000000-0000-4000-8000-000000000002";
  const next = root + "?$skipToken=PRIVATE";
  respond({ value: [{ ...assigned, details: { description: "PRIVATE" } }], "@odata.nextLink": next });
  const page = await reader.read(grant, op, {});
  assert.equal(calls[0]?.url, root);
  assert.ok(page.cursor && !page.deltaCursor && !page.complete);
  assert.deepEqual(page.items, [{ ...assigned, id: ref(page), removed: false }]);
  respond({ value: [{ id: assigned.id, "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
  const final = await reader.read(grant, op, {}, page.cursor);
  assert.equal(calls[1]?.url, next);
  assert.ok(!final.cursor && final.deltaCursor && final.complete);
  assert.deepEqual(final.items, [{ id: ref(final), removed: true }]);
  assert.doesNotMatch(JSON.stringify([page, final]), /PRIVATE|graph[.]microsoft|257e|Task0123/);
  for (const changed of [{ generation: 2 }, { lineage: "changed" }, { identity: { ...grant.identity, oid: "other" } }]) {
    await assert.rejects(reader.read({ ...grant, ...changed }, op, {}, final.deltaCursor), { code: "invalid_cursor" });
  }
  await assert.rejects(reader.read(grant, "tasks.planner.assigned", {}, final.deltaCursor), { code: "invalid_cursor" });
  for (const result of [page, final]) {
    await assert.rejects(reader.read(grant, "tasks.planner.details", { plannerTaskId: ref(result) }));
    await assert.rejects(reader.read(grant, "tasks.planner.requirements", { plannerTaskId: ref(result) }));
  }
  await assert.rejects(reader.read(grant, op, { limit: 10 }), { code: "invalid_arguments" });
  assert.equal(calls.length, 2);
  respond({ value: [], "@odata.deltaLink": root + "?$deltaToken=next" });
  await reader.read(grant, op, {}, final.deltaCursor);
  assert.equal(calls[2]?.url, state);
});

test("assignment summaries compare the signed-in identity without disclosing user map keys", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const oid = "aaaaaaaa-0000-4000-8000-000000000001";
  grant.identity.oid = oid;
  const task = await read("planner.assigned", {}, "v1.0/me/planner/tasks", assigned, taskFields);
  const plannerTaskId = ref(task);
  const args = { plannerTaskId };
  const other = "bbbbbbbb-0000-4000-8000-000000000002";
  const assignedDateTime = "2015-03-25T18:38:21.956Z";
  const mine = { assignedDateTime, assignedBy: { user: { id: "PRIVATE" } } };
  const row = { id: assigned.id, assignments: { [oid.toUpperCase()]: mine, [other]: {} } };
  const op = "tasks.planner.assignments";
  respond(row);
  const page = await reader.read(grant, op, args);
  assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/beta/planner/tasks/" + assigned.id);
  assert.deepEqual(page.items, [{ id: plannerTaskId, assignedToMe: true, assigneeCount: 2,
    assignments: [{ me: true, assignedDateTime }, { me: false, assignedDateTime: null }] }]);
  respond({ id: assigned.id, assignments: {} });
  assert.deepEqual((await reader.read(grant, op, args)).items,
    [{ id: plannerTaskId, assignedToMe: false, assigneeCount: 0, assignments: [] }]);
  for (const assignments of [{ bad: {} }, null, { [oid]: "invalid" }, { [oid]: { assignedDateTime: "PRIVATE" } },
    { [oid]: mine, [oid.toUpperCase()]: mine }]) {
    respond({ id: assigned.id, assignments });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  }
  respond({ ...row, id: "Other" });
  await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  const before = calls.length;
  await assert.rejects(reader.read(grant, op, { ...args, oid: other }), { code: "invalid_arguments" });
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== op) }, op, args), { code: "unavailable" });
  assert.equal(calls.length, before);
});

test("direct Task reads are individually registered", () => {
  for (const read of heldTaskReads) {
    assert.ok(evidenceReads.includes(read));
    assert.ok(extraReads.includes(read));
  }
});

test("account task selectors are closed and have no external account argument", () => {
  for (const spec of taskSelfSpecs()) {
    const read = defineRead(spec);
    assert.equal(read.transport.target, "users");
    assert.equal(JSON.parse(read.transport.preconditions).taskSelf, true);
    assert.doesNotMatch(read.operation.signature, /userId|tenantId|accountId/);
    for (const identity of [undefined, { oid: team.id }, { tid: team.id, oid: "invalid" }]) {
      assert.throws(() => read.plan(spec.example, identity), { code: "unavailable" });
    }
    for (const override of [
      { taskSelf: undefined }, { path: spec.path.replace("{user-id}", "other") },
      { op: "tasks.todo.self.other" }, { scope: "Tasks.Read.All" }, { fields: { webUrl: "string" } },
      { args: { ...spec.args, userId: "guid" } }, { ids: { ...spec.ids, "user-id": "userId" } },
    ] as const) assert.throws(() => defineRead({ ...spec, ...override }));
  }
});

test("account To Do references are scoped to subject, original list, parent task and the individual child choice", async t => {
  const { grant, reader, read, calls, respond } = fixture(t);
  grant.identity = { tid: team.id, oid: unifiedPlan.id };
  const root = "v1.0/users/" + grant.identity.oid + "/todo/lists";
  const todoListId = ref(await read("todo.self.lists", {}, root, list, listFields));
  const listPath = root + "/ListA%3D";
  await read("todo.self.list", { todoListId }, listPath, list, listFields, true);
  const todoTaskId = ref(await read("todo.self.tasks", { todoListId }, listPath + "/tasks", todo, todoFields));
  const args = { todoListId, todoTaskId };
  const taskPath = listPath + "/tasks/TaskA%3D";
  await read("todo.self.task", args, taskPath, { ...todo, startDateTime: null, completedDateTime: null, isReminderOn: false },
    todoFields + ",startDateTime,completedDateTime,isReminderOn", true);
  const rows = [
    ["checklist", "step", "checklistItems", "stepId", { id: "Step", displayName: "Check", isChecked: false },
      undefined, { checkedDateTime: null, createdDateTime: "2026-01-01T00:00:00Z" }, "id,displayName,isChecked,checkedDateTime,createdDateTime"],
    ["references", "reference", "linkedResources", "referenceId", { id: "Link", displayName: "https://PRIVATE", applicationName: "PRIVATE@example.invalid" },
      "id,displayName,applicationName", {}, "id,displayName,applicationName"],
    ["attachments", "attachment", "attachments", "attachmentId", { id: "File", name: "Brief", size: 5, contentType: "text/plain" },
      "id,name,size,contentType", { lastModifiedDateTime: null }, "id,name,size,contentType,lastModifiedDateTime"],
  ] as const;
  const other = ref(await read("todo.self.tasks", { todoListId }, listPath + "/tasks", { ...todo, id: "OtherTask" }, todoFields));
  for (const [collection, name, path, key, row, select, extra, detail] of rows) {
    const parent = taskPath + "/" + path;
    const page = await read("todo.self." + collection, args, parent, row, select);
    const child = { ...args, [key]: ref(page) };
    const current = await read("todo.self." + name, child, parent + "/" + row.id, { ...row, ...extra }, detail, true);
    assert.equal(current.items[0]?.id, ref(page));
    if (name === "attachment") {
      const masked = await read("todo.self.attachment", child, parent + "/File",
        { ...row, ...extra, name: "https://PRIVATE", contentType: "text/plain?PRIVATE" }, detail, true);
      assert.equal(masked.items[0]?.name, null);
      assert.equal(masked.items[0]?.contentType, null);
      const op = "tasks.todo.self.attachmentText";
      respond(new Response("Notes"));
      assert.deepEqual((await reader.read(grant, op, child)).items, [{ text: "Notes" }]);
      assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/" + parent + "/File/$value");
      const before = calls.length;
      await assert.rejects(reader.read(grant, "tasks.todo.attachmentText", child));
      await assert.rejects(reader.read({ ...grant, identity: { ...grant.identity, oid: team.id } }, op, child));
      assert.equal(calls.length, before);
      respond(new Response("https://example.invalid/"));
      await assert.rejects(reader.read(grant, op, child), { code: "provider_error" });
    }
    if (name === "reference") assert.deepEqual(current.items, [{ id: ref(page), displayName: null, applicationName: null }]);
    const before = calls.length;
    await assert.rejects(reader.read(grant, "tasks.todo.self." + name, { ...child, todoTaskId: other }));
    await assert.rejects(reader.read(grant, "tasks.todo." + name, child));
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "tasks.todo.self." + collection) },
      "tasks.todo.self." + name, child));
    assert.equal(calls.length, before);
  }
  const me = ref(await read("todo.lists", {}, "v1.0/me/todo/lists", list, listFields));
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.todo.self.tasks", { todoListId: me }));
  await assert.rejects(reader.read(grant, "tasks.todo.tasks", { todoListId }));
  await assert.rejects(reader.read(grant, "tasks.todo.self.lists", { userId: team.id }));
  await assert.rejects(reader.read({ ...grant, identity: { ...grant.identity, oid: unifiedTask.id } }, "tasks.todo.self.task", args));
  assert.equal(calls.length, before);
});

test("account delta changes cannot cross subjects, list references, versions or /me", async t => {
  const { grant, reader, read, calls, respond } = fixture(t);
  grant.identity = { tid: team.id, oid: unifiedPlan.id };
  const lists = "v1.0/users/" + unifiedPlan.id + "/todo/lists";
  const todoListId = ref(await read("todo.self.lists", {}, lists, list, listFields));
  for (const [name, path, args, row] of [
    ["listDelta", lists + "/delta", {}, list],
    ["taskDelta", lists + "/ListA%3D/tasks/delta", { todoListId }, todo],
  ] as const) {
    const root = "https://graph.microsoft.com/" + path;
    const op = "tasks.todo.self." + name;
    const next = root + "?$skiptoken=next";
    const state = root + "?$deltatoken=state";
    respond({ value: [row], "@odata.nextLink": next });
    const first = await reader.read(grant, op, args);
    assert.ok(first.cursor);
    assert.equal(calls.at(-1)?.url, root);
    respond({ value: [], "@odata.deltaLink": state });
    const end = await reader.read(grant, op, args, first.cursor);
    assert.equal(calls.at(-1)?.url, next);
    assert.ok(end.deltaCursor);
    await reader.read(grant, op, args, end.deltaCursor);
    assert.equal(calls.at(-1)?.url, state);
    if (name === "listDelta") assert.equal(calls.at(-1)?.headers.get("Prefer"), "odata.maxpagesize=10");
    const before = calls.length;
    await assert.rejects(reader.read(grant, "tasks.todo." + name, args, end.deltaCursor));
    await assert.rejects(reader.read({ ...grant, identity: { ...grant.identity, tid: unifiedTask.id } }, op, args, end.deltaCursor));
    assert.equal(calls.length, before);
    for (const bad of [state.replace(unifiedPlan.id, team.id), state.replace("users/" + unifiedPlan.id, "me"),
      state.replace("v1.0", "beta"), state + "&$select=id", next]) {
      respond({ value: [row], "@odata.deltaLink": bad });
      await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    }
  }
});

test("account Planner choices bind the subject, suppress raw IDs and keep roster and history evidence separate", async t => {
  const { grant, reader, read, calls, respond } = fixture(t);
  grant.identity = { tid: team.id, oid: unifiedPlan.id };
  const root = "/users/" + unifiedPlan.id + "/planner";
  for (const [name, version, suffix, row, select] of [
    ["assigned", "v1.0", "tasks", assigned, "title,percentComplete,dueDateTime"],
    ["myDay", "beta", "myDayTasks", { ...assigned, isOnMyDay: true }, "title,percentComplete,dueDateTime,isOnMyDay"],
    ["plans", "v1.0", "plans", plan, "title,createdDateTime"],
    ["recent", "beta", "recentPlans", plan, "title,createdDateTime"],
    ["favorites", "beta", "favoritePlans", plan, "title,createdDateTime"],
  ] as const) {
    const result = await read("planner.self." + name, {}, version + root + "/" + suffix, row, select);
    assert.equal(result.items[0]?.id, undefined);
    assert.equal(result.items[0]?.title, row.title);
  }
  const activity = await read("planner.self.activity", {}, "beta" + root,
    { id: unifiedPlan.id, favoritePlanReferences: { [plan.id]: { title: "PRIVATE" } }, recentPlanReferences: {} }, undefined, true);
  assert.deepEqual(activity.items, [{ favoriteReferencesReturned: 1, lastAccessedInPastDay: [] }]);
  respond({ value: [{ ...plan, rosterId: "PRIVATE", container: { type: "roster", containerId: team.id } }] });
  const op = "tasks.planner.self.rosterPlans";
  const roster = await reader.read(grant, op, {});
  const rosterId = roster.items[0]?.rosterId;
  assert.ok(typeof rosterId === "string" && rosterId.startsWith("ref_"));
  assert.deepEqual(roster.items, [{ title: plan.title, createdDateTime: null, rosterId }]);
  const url = new URL(calls.at(-1)!.url);
  assert.equal(url.pathname, "/beta" + root + "/rosterPlans");
  assert.equal(url.searchParams.get("$select"), "title,createdDateTime,container");
  assert.equal(url.searchParams.size, 1);
  respond({ value: [{ ...plan, container: { type: "group" } }] });
  await assert.rejects(reader.read(grant, op, {}), { code: "provider_error" });
});

test("roster plans and delta require the account roster container on every row including removals", async t => {
  const { grant, reader, calls, respond, records } = fixture(t);
  grant.identity = { tid: team.id, oid: unifiedPlan.id };
  const issuer = "tasks.planner.self.rosterPlans";
  const list = "tasks.planner.rosterPlans";
  const delta = "tasks.planner.rosterDelta";
  const key = "R".repeat(28);
  const container = { type: "roster", containerId: key, url: "PRIVATE" };
  const row = { ...plan, container };
  respond({ value: [row] });
  const rosterId = (await reader.read(grant, issuer, {})).items[0]?.rosterId;
  const args = { rosterId };
  const path = "https://graph.microsoft.com/beta/planner/rosters/";
  assert.deepEqual((await reader.read(grant, list, args)).items, [{ title: plan.title, createdDateTime: null }]);
  assert.equal(calls.at(-1)?.url, path + key + "/plans?%24select=title%2CcreatedDateTime%2Ccontainer");
  const state = path + "('" + key + "')/plans?deltatoken=round";
  respond({ value: [row], "@odata.deltaLink": state });
  const page = await reader.read(grant, delta, args);
  assert.equal(calls.at(-1)?.url, path + key + "/plans/delta");
  assert.ok(page.deltaCursor);
  assert.deepEqual(page.items, [{ id: ref(page), title: plan.title, removed: false }]);
  respond({ value: [{ ...row, "@removed": { reason: "changed" } }], "@odata.deltaLink": state });
  const change = await reader.read(grant, delta, args, page.deltaCursor);
  assert.equal(calls.at(-1)?.url, state);
  assert.deepEqual(change.items, [{ id: ref(change), removed: true }]);
  const before = calls.length;
  for (const op of [list, delta]) {
    await assert.rejects(reader.read(grant, op, { rosterId: key }));
    await assert.rejects(reader.read(grant, op, { rosterId: ref(change) }));
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== issuer) }, op, args));
  }
  assert.equal(calls.length, before);
  const size = records.size;
  for (const parent of [undefined, { ...container, type: "group" }, { ...container, containerId: team.id }]) {
    respond({ value: [{ ...row, container: parent }] });
    await assert.rejects(reader.read(grant, list, args), { code: "provider_error" });
    respond({ value: [row, { ...row, container: parent, "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
    await assert.rejects(reader.read(grant, delta, args), { code: "provider_error" });
  }
  for (const bad of [state.replace(key, team.id), state.replace("rosters", "groups"), state + "&x", state.replace("deltatoken", "skiptoken")]) {
    respond({ value: [row], "@odata.deltaLink": bad });
    await assert.rejects(reader.read(grant, delta, args), { code: "provider_error" });
  }
  assert.equal(records.size, size);
});

test("To Do list delta binds the delegated read, isolates deleted lists and distinguishes next and later rounds", async t => {
  const { grant, reader, calls, respond, records } = fixture(t);
  const op = "tasks.todo.listDelta";
  const root = "https://graph.microsoft.com/v1.0/me/todo/lists/delta";
  const next = root + "?$skiptoken=page";
  const state = root + "?%24deltatoken=round";
  const contract = heldTaskReads.find(r => r.right.id === op);
  assert.ok(contract);
  assert.deepEqual(contract.right.scopes, ["Tasks.ReadWrite"]);
  assert.equal(contract.right.effect, "read");
  assert.equal(JSON.parse(contract.transport.preconditions).taskDeltaPrefer, "odata.maxpagesize=10");
  respond({ value: [{ ...list, tasks: ["PRIVATE"] }], "@odata.nextLink": next });
  const page = await reader.read(grant, op, {});
  assert.ok(page.cursor && !page.deltaCursor);
  assert.deepEqual(page.items, [{ id: ref(page), displayName: list.displayName, isOwner: false, isShared: true, removed: false }]);
  respond({ value: [{ ...list, displayName: "PRIVATE", "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
  const end = await reader.read(grant, op, {}, page.cursor);
  assert.deepEqual(end.items, [{ id: ref(end), removed: true }]);
  assert.ok(end.deltaCursor && !end.cursor);
  assert.doesNotMatch(JSON.stringify([page, end]), /PRIVATE|ListA|microsoft|skiptoken|deltatoken/);
  respond({ value: [], "@odata.deltaLink": state });
  await reader.read(grant, op, {}, end.deltaCursor);
  assert.deepEqual(calls.map(r => r.url), [root, next, state]);
  for (const call of calls) {
    assert.equal(call.method, "GET");
    assert.equal(call.headers.get("Prefer"), "odata.maxpagesize=10");
  }
  for (const result of [page, end]) {
    await assert.rejects(reader.read(grant, "tasks.todo.taskDelta", { todoListId: ref(result) }));
  }
  for (const other of [{ generation: 2 }, { identity: { ...grant.identity, oid: "other" } },
    { rights: grant.rights.filter(r => r.id !== op) },
    { rights: grant.rights.map(r => r.id === op ? { ...r, scopes: ["Tasks.Read"] } : r) }]) {
    await assert.rejects(reader.read({ ...grant, ...other }, op, {}, end.deltaCursor));
  }
  await assert.rejects(reader.read(grant, op, { limit: 10 }));
  assert.equal(calls.length, 3);
  const size = records.size;
  for (const link of [next, state + "&x", state.replace("/me/", "/users/other/"), state.replace("v1.0", "beta"),
    state.replace("lists/", "lists/ListA/tasks/"), state.replace("round", "a%2526b")]) {
    respond({ value: [list], "@odata.deltaLink": link });
    await assert.rejects(reader.read(grant, op, {}), { code: "provider_error" });
  }
  respond({ value: Array(11).fill(list), "@odata.deltaLink": state });
  await assert.rejects(reader.read(grant, op, {}), { code: "too_large" });
  assert.equal(records.size, size);
});

test("To Do changes use only the sealed list, including the documented unescaped ID padding", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const lists = async (id: string) => ref(await read("todo.lists", {}, "v1.0/me/todo/lists", { ...list, id }, listFields));
  const args = { todoListId: await lists(list.id) };
  const other = await lists("ListB=");
  const op = "tasks.todo.taskDelta";
  const root = "https://graph.microsoft.com/v1.0/me/todo/lists/ListA%3D/tasks/delta";
  const next = root + "?$skiptoken=page";
  const final = root.replace("%3D", "=") + "?$deltatoken=PRIVATE";
  respond({ value: [{ ...todo, body: "PRIVATE" }], "@odata.nextLink": next });
  const page = await reader.read(grant, op, args);
  assert.equal(calls.at(-1)?.url, root);
  assert.ok(page.cursor && !page.complete && !page.deltaCursor);
  assert.doesNotMatch(JSON.stringify(page), /PRIVATE|TaskA|ListA|graph[.]microsoft/);
  assert.equal(page.items[0]?.title, todo.title);
  respond({ value: [{ id: todo.id, "@removed": { reason: "deleted" } }], "@odata.deltaLink": final });
  const end = await reader.read(grant, op, args, page.cursor);
  assert.equal(calls.at(-1)?.url, next);
  assert.ok(end.complete && end.deltaCursor && !end.cursor);
  assert.deepEqual(end.items, [{ id: ref(end), removed: true }]);
  const before = calls.length;
  await assert.rejects(reader.read(grant, op, { todoListId: other }, end.deltaCursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, op, { todoListId: list.id }));
  await assert.rejects(reader.read(grant, "tasks.todo.task", { ...args, todoTaskId: ref(page) }));
  assert.equal(calls.length, before);
  respond({ value: [], "@odata.deltaLink": final });
  await reader.read(grant, op, args, end.deltaCursor);
  assert.equal(calls.at(-1)?.url, final);
  respond({ value: [], "@odata.deltaLink": final.replace("ListA", "ListB") });
  await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
});

test("plan rights report flags only and bucket changes cannot escape the plan", async t => {
  const { grant, reader, calls, read, respond } = fixture(t);
  const plannerPlanId = ref(await read("planner.plans", {}, "v1.0/me/planner/plans", plan, "id,title,createdDateTime"));
  const args = { plannerPlanId };
  const path = "beta/planner/plans/" + plan.id;
  const usageRights = { allowView: true, allowEdit: false, allowPrint: false, allowCopy: false, allowExport: false };
  for (const flags of [usageRights, null]) {
    const data = { hasSensitivityLabel: !!flags, usageRights: flags };
    const page = await read("planner.usageRights", args, path + "/getUsageRights", { planId: plan.id, ...data }, undefined, true);
    assert.deepEqual(page.items, [data]);
  }
  respond({ planId: "Other", hasSensitivityLabel: true, usageRights });
  await assert.rejects(reader.read(grant, "tasks.planner.usageRights", args), { code: "provider_error" });
  const op = "tasks.planner.bucketDelta";
  const state = "https://graph.microsoft.com/beta/planner/plans('" + plan.id + "')/buckets?deltatoken=0%257eabc";
  respond({ value: [bucket], "@odata.deltaLink": state });
  const page = await reader.read(grant, op, args);
  assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/" + path + "/buckets/delta");
  assert.ok(page.deltaCursor);
  assert.deepEqual(page.items, [{ id: ref(page), name: bucket.name, removed: false }]);
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.bucket", { plannerBucketId: ref(page) }));
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "tasks.planner.plans") },
    op, args, page.deltaCursor));
  assert.equal(calls.length, before);
  respond({ value: [], "@odata.deltaLink": state });
  await reader.read(grant, op, args, page.deltaCursor);
  assert.equal(calls.at(-1)?.url, state);
  respond({ value: [{ ...bucket, planId: "Other" }], "@odata.deltaLink": state });
  await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
});

const team = { id: "00000000-0000-4000-8000-000000000001", displayName: "Group", isArchived: false };
const unifiedPlan = { id: "00000000-0000-4000-8000-000000000002", displayName: "Unified" };
const unifiedTask = { id: "00000000-0000-4000-8000-000000000003", displayName: "Report", status: "inProgress" };

test("the Planner collection compiler rejects filters without their exact sealed producer and fixed projection", () => {
  const entry = heldTaskReads.find(r => r.right.id === "tasks.planner.tasksByPlan");
  assert.ok(entry);
  const t = entry.transport;
  const { args, consumes } = JSON.parse(t.preconditions);
  const spec: ReadSpec = {
    ...t, version: "v1.0", method: "GET", paging: "page", effect: "read", op: t.id, revision: "1",
    args, consumes, skipSelect: true, skipTop: true, fields: JSON.parse(t.projection), topic: "tasks.planner", source: "Planner",
    terms: "plan", label: { en: "Plan", es: "Plan", ja: "プラン" }, description: "Read tasks.", example: { plannerPlanId: plan.id },
  };
  assert.deepEqual(defineRead(spec).transport, t);
  for (const override of [
    { op: "tasks.planner.planTasks" }, { path: "/planner/tasks_v2" }, { scope: "Tasks.ReadWrite" }, { consumes: undefined },
    { fields: { title: "string", planId: "string" } }, { version: "beta" }, { skipSelect: undefined },
    { consumes: { plannerPlanId: { ...consumes.plannerPlanId, from: ["tasks.planner.unifiedPlans"] } } },
    { filter: { field: "title", arg: "plannerPlanId", op: "eq" } },
  ] as const) assert.throws(() => defineRead({ ...spec, ...override }));
});

test("Planner filters use verified parent IDs only and recheck Basic and Unified rows before projection", async t => {
  const { reader, grant, respond, calls, read } = fixture(t);
  respond({ value: [team] });
  const teamId = ref(await reader.read(grant, "teams.joined", {}));
  const plannerPlanId = ref(await read("planner.plans", {}, "v1.0/me/planner/plans", plan, "id,title,createdDateTime"));
  const container = { containerId: team.id, containerType: "group" };
  const unifiedPlanId = ref(await read("planner.unifiedGroupPlans", { teamId }, "beta/groups/" + team.id + "/planner/plans_v2",
    { ...unifiedPlan, container }, "id,displayName,container"));
  for (const [name, path, args, filter, row, expected] of [
    ["byOwner", "v1.0/planner/plans", { teamId }, "owner eq '" + team.id + "'",
      { ...plan, owner: team.id, container: { containerId: team.id, type: "group" } }, { title: plan.title, createdDateTime: null }],
    ["unifiedByGroup", "beta/planner/plans_v2", { teamId }, "container/containerType eq 'group' and container/containerId eq '" + team.id + "'",
      { ...unifiedPlan, container }, { displayName: unifiedPlan.displayName }],
    ["bucketsByPlan", "v1.0/planner/buckets", { plannerPlanId }, "planId eq '" + plan.id + "'", bucket, { name: bucket.name }],
    ["tasksByPlan", "v1.0/planner/tasks", { plannerPlanId }, "planId eq '" + plan.id + "'",
      { ...assigned, planId: plan.id }, { title: assigned.title, percentComplete: 0, dueDateTime: assigned.dueDateTime }],
    ["unifiedByPlan", "beta/planner/tasks_v2", { unifiedPlanId }, "planId eq '" + unifiedPlan.id + "'",
      { ...unifiedTask, planId: unifiedPlan.id }, { displayName: unifiedTask.displayName, status: unifiedTask.status }],
  ] as const) {
    const op = "tasks.planner." + name;
    const url = new URL("https://graph.microsoft.com/" + path);
    url.searchParams.set("$filter", filter);
    url.search = url.search.replaceAll("+", "%20");
    const next = url.href + "&$skiptoken=page";
    respond({ value: [{ ...row, notes: "PRIVATE" }], "@odata.nextLink": next });
    const result = await reader.read(grant, op, args);
    assert.equal(calls.at(-1)?.url, url.href);
    assert.deepEqual(result.items, [expected]);
    assert.ok(result.cursor);
    respond({ value: [] });
    await reader.read(grant, op, args, result.cursor);
    assert.equal(calls.at(-1)?.url, next);
    respond({ value: [row, { ...row, owner: "other", planId: "other", container: { ...container, containerId: "other" } }] });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    respond({ value: [row], "@odata.nextLink": next.replace("%24filter", "other") });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    const before = calls.length;
    await assert.rejects(reader.read(grant, op, { ...args, filter }));
    await assert.rejects(reader.read(grant, op, {}));
    const revoked = "plannerPlanId" in args ? "tasks.planner.plans" : "teams.joined";
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== revoked) }, op, args));
    assert.equal(calls.length, before);
  }
  respond({ value: [{ ...plan, owner: team.id, container: { containerId: team.id, type: "roster" } }] });
  await assert.rejects(reader.read(grant, "tasks.planner.byOwner", { teamId }), { code: "provider_error" });
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.tasksByPlan", { plannerPlanId: unifiedPlanId }));
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedByPlan", { unifiedPlanId: plannerPlanId }));
  assert.equal(calls.length, before);
});

test("plan task delta stays on the selected Basic plan across pages, tombstones and rounds", async t => {
  const { reader, grant, respond, calls, read, records } = fixture(t);
  const root = "https://graph.microsoft.com/beta/planner/";
  const op = "tasks.planner.planTaskDelta";
  const plannerPlanId = ref(await read("planner.plans", {}, "v1.0/me/planner/plans", plan, "id,title,createdDateTime"));
  const args = { plannerPlanId };
  const first = root + "tasks/delta?%24filter=planId%20eq%20%27" + plan.id + "%27";
  const next = first + "&$skipToken=page";
  const state = root + "plans('" + plan.id + "')/tasks?%24expand=details&%24deltatoken=round";
  const row = { ...assigned, planId: plan.id, details: "PRIVATE" };
  respond({ value: [row], "@odata.nextLink": next });
  const initial = await reader.read(grant, op, args);
  assert.equal(calls.at(-1)?.url, first);
  assert.ok(initial.cursor);
  assert.deepEqual(initial.items, [{ ...assigned, id: ref(initial), removed: false }]);
  respond({ value: [{ ...row, "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
  const result = await reader.read(grant, op, args, initial.cursor);
  assert.equal(calls.at(-1)?.url, next);
  assert.ok(result.deltaCursor);
  assert.deepEqual(result.items, [{ id: ref(result), removed: true }]);
  respond({ value: [], "@odata.deltaLink": state });
  await reader.read(grant, op, args, result.deltaCursor);
  assert.equal(calls.at(-1)?.url, state);
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.task", { plannerTaskId: ref(initial) }));
  await assert.rejects(reader.read(grant, "tasks.planner.assignedDelta", {}, result.deltaCursor));
  await assert.rejects(reader.read(grant, op, { plannerPlanId: plan.id }));
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "tasks.planner.plans") },
    op, args, result.deltaCursor));
  assert.equal(calls.length, before);
  const saved = records.size;
  for (const bad of [{ ...row, planId: "other" }, { id: row.id, "@removed": { reason: "changed" } }]) {
    respond({ value: [row, bad], "@odata.deltaLink": state });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  }
  for (const bad of [state.replace(plan.id, "other"), state.replace("details", "assignments"), state + "&x", next]) {
    respond({ value: [row], "@odata.deltaLink": bad });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  }
  assert.equal(records.size, saved);
});

test("group plans require a joined team and preserve read authority through Unified plan and task navigation", async t => {
  const { reader, grant, respond, calls, read } = fixture(t);
  respond({ value: [team] });
  const teamId = ref(await reader.read(grant, "teams.joined", {}));
  const group = "/groups/" + team.id + "/planner/plans";
  const basic = await read("planner.groupPlans", { teamId }, "v1.0" + group, { ...plan, owner: team.id },
    "title,createdDateTime,owner");
  assert.deepEqual(basic.items, [{ title: plan.title, createdDateTime: null }]);
  respond({ value: [{ ...plan, owner: "other" }] });
  await assert.rejects(reader.read(grant, "tasks.planner.groupPlans", { teamId }), { code: "provider_error" });
  respond({ value: [{ ...unifiedPlan, container: { containerId: "other" } }] });
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedGroupPlans", { teamId }), { code: "provider_error" });
  respond({ value: [{ ...unifiedPlan, container: { containerId: team.id, containerType: "user" } }] });
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedGroupPlans", { teamId }), { code: "provider_error" });
  const unifiedPlanId = ref(await read("planner.unifiedGroupPlans", { teamId }, "beta" + group + "_v2",
    { ...unifiedPlan, container: { containerId: team.id, containerType: "group" } }, "id,displayName,container"));
  const path = "beta/planner/plans_v2/" + unifiedPlan.id;
  const args = { unifiedPlanId };
  const current = await read("planner.unifiedPlan", args, path,
    { ...unifiedPlan, lastModifiedDateTime: null, hasChat: true }, "displayName,id,lastModifiedDateTime,hasChat", true);
  assert.equal(current.items[0]?.id, unifiedPlanId);
  const buckets = await read("planner.unifiedBuckets", args, path + "/buckets",
    { displayName: "Reports", id: "PRIVATE", lastModifiedDateTime: null, planId: unifiedPlan.id },
    "displayName,lastModifiedDateTime,planId");
  assert.deepEqual(buckets.items, [{ displayName: "Reports", lastModifiedDateTime: null }]);
  for (const op of ["unifiedBuckets", "unifiedTasks"]) {
    respond({ value: [{ ...unifiedTask, lastModifiedDateTime: null, planId: "other" }] });
    await assert.rejects(reader.read(grant, "tasks.planner." + op, args), { code: "provider_error" });
  }
  const unifiedTaskId = ref(await read("planner.unifiedTasks", args, path + "/tasks",
    { ...unifiedTask, planId: unifiedPlan.id }, "displayName,id,status,planId"));
  const detail = { ...unifiedTask, priority: 1, percentComplete: 20, completedDateTime: null };
  const result = await read("planner.unifiedTask", { unifiedTaskId }, "beta/planner/tasks_v2/" + unifiedTask.id,
    detail, "displayName,id,status,priority,percentComplete,completedDateTime", true);
  assert.deepEqual(result.items, [{ ...detail, id: unifiedTaskId }]);
  respond({ ...detail, id: "other" });
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedTask", { unifiedTaskId }), { code: "provider_error" });
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.groupPlans", { teamId: team.id }));
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedPlan", { unifiedPlanId: unifiedPlan.id }));
  await assert.rejects(reader.read(grant, "tasks.planner.plan", { plannerPlanId: unifiedPlanId }));
  await assert.rejects(reader.read(grant, "tasks.planner.task", { plannerTaskId: unifiedTaskId }));
  await assert.rejects(reader.read(grant, "tasks.planner.requirements", { plannerTaskId: unifiedTaskId }));
  for (const revoked of ["teams.joined", "tasks.planner.unifiedGroupPlans", "tasks.planner.unifiedTasks"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== revoked) },
      "tasks.planner.unifiedTask", { unifiedTaskId }));
  }
  assert.equal(calls.length, before);
});

test("a channel stays bound to its joined team and Unified container", async t => {
  const { reader, grant, respond, calls, read } = fixture(t);
  respond({ value: [team] });
  const teamId = ref(await reader.read(grant, "teams.joined", {}));
  respond({ value: [{ ...team, id: "00000000-0000-4000-8000-000000000004" }] });
  const other = ref(await reader.read(grant, "teams.joined", {}));
  const channel = { id: "19:example@thread.tacv2", displayName: "Budget", membershipType: "shared" };
  respond({ value: [channel] });
  const channelId = ref(await reader.read(grant, "teams.channels", { teamId }));
  const args = { teamId, channelId };
  const path = "beta/teams/" + team.id + "/channels/" + encodeURIComponent(channel.id) + "/planner/plans";
  const key = team.id + "/channels/" + channel.id;
  const basic = await read("planner.channelPlans", args, path, { ...plan, container: { type: "teamsChannel", containerId: key } });
  for (const container of [undefined, { type: "teamsChannel", containerId: channel.id },
    { type: "group", containerId: key }, { type: "teamsChannel", containerId: key.replace(team.id, unifiedPlan.id) }]) {
    respond({ value: [{ ...plan, container }] });
    await assert.rejects(reader.read(grant, "tasks.planner.channelPlans", args), { code: "provider_error" });
  }
  assert.deepEqual(basic.items, [{ title: plan.title, createdDateTime: null }]);
  const unifiedPlanId = ref(await read("planner.unifiedChannelPlans", args, path + "_v2",
    { ...unifiedPlan, container: { containerId: channel.id, containerType: "teamsChannel" } }, "displayName,id,container"));
  respond({ value: [{ ...unifiedPlan, container: { containerId: channel.id, containerType: "unknownFutureValue" } }] });
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedChannelPlans", args), { code: "provider_error" });
  respond({ value: [{ ...unifiedPlan, container: { containerId: team.id } }] });
  await assert.rejects(reader.read(grant, "tasks.planner.unifiedChannelPlans", args), { code: "provider_error" });
  const before = calls.length;
  for (const op of ["channelPlans", "unifiedChannelPlans"]) {
    await assert.rejects(reader.read(grant, "tasks.planner." + op, { teamId: other, channelId }));
    await assert.rejects(reader.read(grant, "tasks.planner." + op, { teamId, channelId: channel.id }));
  }
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "teams.channels") },
    "tasks.planner.unifiedTasks", { unifiedPlanId }));
  assert.equal(calls.length, before);
});

test("Unified user roots derive their sole account from the grant and bind descendants to the original read", async t => {
  const { reader, grant, respond, calls } = fixture(t);
  const identity = { oid: "00000000-0000-4000-8000-000000000005", tid: "00000000-0000-4000-8000-000000000006" };
  const account = { ...grant, identity };
  for (const assigned of [true, false]) {
    const root = "tasks.planner." + (assigned ? "unifiedAssigned" : "unifiedPlans");
    const target = "tasks.planner." + (assigned ? "unifiedTask" : "unifiedPlan");
    const segment = assigned ? "tasks_v2" : "plans_v2";
    const row = assigned ? unifiedTask : unifiedPlan;
    respond({ value: [{ ...row, notes: "PRIVATE", container: { containerId: identity.oid }, planId: "PRIVATE" }] });
    const page = await reader.read(account, root, {});
    const url = new URL(calls.at(-1)!.url);
    assert.equal(url.pathname, "/beta/users/" + identity.oid + "/planner/" + segment);
    assert.deepEqual(Object.fromEntries(url.searchParams), { $select: assigned ? "id,displayName,status" : "id,displayName", $top: "5" });
    const token = ref(page);
    assert.deepEqual(page.items, [{ ...row, id: token }]);
    const args = assigned ? { unifiedTaskId: token } : { unifiedPlanId: token };
    respond({ ...row, priority: 1, percentComplete: 50, completedDateTime: null, lastModifiedDateTime: null, hasChat: null });
    const detail = await reader.read(account, target, args);
    assert.equal(detail.items[0]?.id, token);
    assert.equal(new URL(calls.at(-1)!.url).pathname, "/beta/planner/" + segment + "/" + row.id);
    const before = calls.length;
    await assert.rejects(reader.read(account, root, { userId: identity.oid }), { code: "invalid_arguments" });
    await assert.rejects(reader.read(account, root, { oid: "other" }), { code: "invalid_arguments" });
    await assert.rejects(reader.read(grant, root, {}), { code: "unavailable" });
    await assert.rejects(reader.read({ ...account, identity: { ...identity, tid: identity.oid } }, target, args));
    await assert.rejects(reader.read({ ...account, identity: { ...identity, oid: identity.tid } }, target, args));
    await assert.rejects(reader.read({ ...account, rights: grant.rights.filter(right => right.id !== root) }, target, args));
    assert.equal(calls.length, before);
  }
});

test("group plan delta checks group ownership, original issuer and the exact OData continuation", async t => {
  const { reader, grant, respond, calls, records } = fixture(t);
  respond({ value: [team] });
  const teamId = ref(await reader.read(grant, "teams.joined", {}));
  const op = "tasks.planner.groupPlanDelta";
  const root = "https://graph.microsoft.com/beta/groups/";
  const state = root + "('" + team.id + "')/planner/plans?deltatoken=0%257etest";
  const row = { ...plan, container: { containerId: team.id, type: "group", url: "PRIVATE" }, sharedWith: "PRIVATE" };
  respond({ value: [row], "@odata.deltaLink": state });
  const page = await reader.read(grant, op, { teamId });
  assert.equal(calls.at(-1)?.url, root + team.id + "/planner/plans/delta");
  assert.ok(page.deltaCursor);
  assert.deepEqual(page.items, [{ id: ref(page), title: plan.title, removed: false }]);
  assert.doesNotMatch(JSON.stringify(page), /PRIVATE|deltatoken/);
  const before = calls.length;
  await assert.rejects(reader.read(grant, "tasks.planner.plan", { plannerPlanId: ref(page) }));
  await assert.rejects(reader.read(grant, op, { teamId: team.id }));
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== "teams.joined") },
    op, { teamId }, page.deltaCursor));
  assert.equal(calls.length, before);
  respond({ value: [{ ...row, "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
  const later = await reader.read(grant, op, { teamId }, page.deltaCursor);
  assert.deepEqual(later.items, [{ id: ref(later), removed: true }]);
  assert.equal(calls.at(-1)?.url, state);
  const saved = records.size;
  for (const container of [undefined, { ...row.container, type: "roster" }, { ...row.container, containerId: "other" }]) {
    respond({ value: [{ ...row, container }], "@odata.deltaLink": state });
    await assert.rejects(reader.read(grant, op, { teamId }), { code: "provider_error" });
    respond({ value: [row, { id: plan.id, container, "@removed": { reason: "deleted" } }], "@odata.deltaLink": state });
    await assert.rejects(reader.read(grant, op, { teamId }, page.deltaCursor), { code: "provider_error" });
    assert.equal(records.size, saved);
  }
  for (const link of [state.replace(team.id, unifiedPlan.id), state.replace("groups/(", "groups("),
    state + "&$expand=details", state.replace("deltatoken", "skipToken"), state.replace("groups/", "planner/rosters/"),
    state.replace("groups/", "x/../groups/"), state.replace("257e", "2526")]) {
    respond({ value: [], "@odata.deltaLink": link });
    await assert.rejects(reader.read(grant, op, { teamId }), { code: "provider_error" });
  }
});

test("personal activity counts only returned references and strips plan identifiers and historical titles", async t => {
  assert.ok(evidenceReads.includes(personalActivity));
  assert.equal(personalActivity.right.id, "tasks.planner.personalActivity");
  assert.equal(personalActivity.transport.authority, personalActivity.right.id);
  assert.deepEqual(personalActivity.right.scopes, ["Tasks.Read"]);
  assert.equal(personalActivity.right.requiresAny, undefined);
  assert.equal(personalActivity.references, undefined);
  const { reader, grant, respond, calls } = fixture(t);
  const actor = { ...grant, identity: { ...grant.identity, oid: team.id } };
  const op = personalActivity.right.id;
  const now = Date.parse("2030-01-02T12:00:00Z");
  t.mock.method(Date, "now", () => now);
  const recent = "2030-01-02T10:11:12.000Z";
  const entry = { planTitle: "PRIVATE", orderHint: "PRIVATE", lastAccessedDateTime: recent };
  const user = { id: team.id, favoritePlanReferences: {
    "@odata.type": "microsoft.graph.plannerFavoritePlanReferenceCollection", [plan.id]: entry,
  }, recentPlanReferences: { [plan.id]: entry, [assigned.id]: { ...entry, lastAccessedDateTime: "2030-01-01T11:59:59Z" } } };
  for (const response of [user, { value: user }]) {
    respond(response);
    const page = await reader.read(actor, op, {});
    assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/beta/me/planner");
    assert.deepEqual(page.items, [{ favoriteReferencesReturned: 1, lastAccessedInPastDay: [recent] }]);
  }
  for (const bad of [{ value: user, ...user }, { value: { ...user, "@odata.nextLink": "PRIVATE" } },
    { ...user, id: unifiedPlan.id }, { ...user, favoritePlanReferences: null },
    { ...user, recentPlanReferences: { [plan.id]: { lastAccessedDateTime: "2030-02-31T00:00:00Z" } } },
    { ...user, recentPlanReferences: { [plan.id]: { lastAccessedDateTime: "2030-01-03T00:00:00Z" } } },
    { ...user, recentPlanReferences: { "@odata.nextLink": "PRIVATE" } }]) {
    respond(bad);
    await assert.rejects(reader.read(actor, op, {}), { code: "provider_error" });
  }
  const before = calls.length;
  await assert.rejects(reader.read({ ...actor, rights: actor.rights.filter(r => r.id !== op) }, op, {}), { code: "unavailable" });
  await assert.rejects(reader.read(actor, op, { userId: team.id }));
  assert.equal(calls.length, before);
});

test("membership plans recheck direct Microsoft 365 group membership around the protected read", async t => {
  assert.ok(evidenceReads.includes(membershipPlans));
  assert.equal(membershipPlans.right.id, "tasks.planner.membershipPlans");
  assert.equal(membershipPlans.transport.authority, membershipPlans.right.id);
  assert.deepEqual(membershipPlans.right.scopes, ["Tasks.Read"]);
  assert.deepEqual(membershipPlans.right.requiresAny, [["mail.groups.memberships"]]);
  assert.deepEqual(groupMembership.right.scopes, ["GroupMember.Read.All"]);
  const proof = JSON.parse(membershipPlans.transport.preconditions);
  assert.deepEqual(proof.consumes, { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } });
  assert.equal(proof.taskContainer, "basicGroup");
  assert.equal(proof.groupMail, true);
  assert.deepEqual(proof.groupMailHelpers, [{
    operationId: "me.ListMemberOf", method: "GET", version: "v1.0", path: "/me/memberOf",
    documentation: "user-list-memberof", scope: "GroupMember.Read.All", authority: "mail.groups.memberships",
    body: null, select: ["id", "groupTypes"], top: 999, consumer: "groups.planner.ListPlans",
  }]);
  const { reader, grant, respond, calls } = fixture(t);
  const op = membershipPlans.right.id;
  const group = { "@odata.type": "#microsoft.graph.group", id: team.id, displayName: "Design", groupTypes: ["Unified"] };
  respond({ value: [group] });
  const groupId = ref(await reader.read(grant, "mail.groups.memberships", {}));
  const row = { ...plan, container: { type: "group", containerId: team.id }, owner: "PRIVATE" };
  const member = { value: [group] };
  const probe = "https://graph.microsoft.com/v1.0/me/memberOf?%24select=id%2CgroupTypes&%24top=999";
  const steps = [member, { value: [row] }, member];
  respond(() => steps.shift());
  const page = await reader.read(grant, op, { groupId });
  assert.deepEqual(page.items, [{ title: plan.title, createdDateTime: plan.createdDateTime }]);
  assert.deepEqual(calls.slice(1).map(r => r.url), [probe,
    "https://graph.microsoft.com/beta/groups/" + team.id + "/planner/plans?%24select=title%2CcreatedDateTime%2Ccontainer&%24top=5", probe]);
  respond({ value: [team] });
  const teamId = ref(await reader.read(grant, "teams.joined", {}));
  const before = calls.length;
  await assert.rejects(reader.read(grant, op, { groupId: teamId }));
  await assert.rejects(reader.read(grant, op, { groupId: team.id }));
  await assert.rejects(reader.read(grant, "tasks.planner.groupPlans", { teamId: groupId }));
  for (const revoked of ["mail.groups.memberships", op]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== revoked) }, op, { groupId }));
  }
  assert.equal(calls.length, before);
  for (const container of [undefined, { containerId: team.id, type: "user" }, { containerId: unifiedPlan.id, type: "group" }]) {
    const replies = [member, { value: [{ ...row, container }] }, member];
    respond(() => replies.shift());
    await assert.rejects(reader.read(grant, op, { groupId }), { code: "provider_error" });
  }
  for (const missing of [{ value: [] }, { value: [{ ...group, groupTypes: [] }] }]) {
    for (const replies of [[missing], [member, { value: [row] }, missing]]) {
      const start = calls.length;
      const expected = replies.length;
      respond(() => replies.shift());
      await assert.rejects(reader.read(grant, op, { groupId }), { code: "provider_error" });
      assert.equal(calls.length - start, expected);
    }
  }
});
