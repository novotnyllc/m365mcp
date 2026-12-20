import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { plannerChanges } from "../../src/changes/planner.ts";
import { reads } from "../../src/reads/tasks.ts";
import { evidenceChanges, extraChanges } from "../../src/registry.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const task = "T".repeat(28);
const anchor = "A".repeat(28);
const key = "00000000-0000-4000-8000-000000000001";
const other = "00000000-0000-4000-8000-000000000002";
const origin = "https://graph.microsoft.com/v1.0/planner/tasks/";
const bucketRoot = "https://graph.microsoft.com/v1.0/planner/buckets/";
const existing = { [key]: { title: "Measure", isChecked: false }, [other]: { title: "Count", isChecked: true } };
const views = {
  moveBucket: "",
  moveInBucket: "bucketTaskBoardFormat", moveInProgress: "progressTaskBoardFormat",
  moveUnassigned: "assignedToTaskBoardFormat", checkStep: "details",
} as const;
type Action = keyof typeof views;
type Row = Record<string, unknown>;

async function fixture(t: TestContext, name: Action, after = false) {
  const entry = plannerChanges.find(e => e.right.id === "tasks.planner." + name);
  assert.ok(entry && evidenceChanges.includes(entry) && extraChanges.includes(entry));
  const { consumes, destination } = JSON.parse(entry.transport.preconditions);
  const issuer = consumes.plannerTaskId ?? consumes.plannerBucketId;
  assert.deepEqual(entry.right.requiresAny, [issuer.from]);
  assert.deepEqual(destination, name === "checkStep" ? undefined : { anchorId: issuer });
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
    rev: "rev", policyVersion: "policy", rights: [...reads, ...plannerChanges].map(e => e.right), recheck() {},
    dispatch(id, prepare) {
      assert.ok(["tasks.planner.assigned", "tasks.planner.plans", "tasks.planner.buckets", entry.right.id].includes(id));
      return prepare("synthetic")();
    },
  };
  const format = "/" + views[name];
  const step = name === "checkStep";
  const column = name === "moveBucket";
  const field = name === "moveUnassigned" ? "unassignedOrderHint" : "orderHint";
  const calls: Request[] = [];
  const row = (id: string, title: string): Row => ({ id, title, "@odata.etag": '"parent"', planId: "P".repeat(28),
    bucketId: "B".repeat(28), assignments: {}, percentComplete: 50, dueDateTime: null });
  const selected = row(task, "Prepare");
  const relative = row(anchor, "Submit");
  const previous: Row = { id: task, "@odata.etag": 'W/"original"', orderHintsByAssignee: {},
    ...(step ? { checklist: structuredClone(existing) } : { [field]: after ? "early" : "recent" }) };
  const reference: Row = { id: anchor, "@odata.etag": '"relative"', orderHintsByAssignee: {}, [field]: "middle" };
  if (column) {
    Object.assign(previous, { planId: selected.planId, name: selected.title });
    Object.assign(reference, { planId: selected.planId, name: relative.title });
  }
  const saved: Row = { ...previous, "@odata.etag": 'W/"next"',
    ...(step ? { checklist: { ...existing, [key]: { title: "Measure", isChecked: true } } } : { [field]: after ? "z" : "a" }) };
  const behavior = { receipt: () => Response.json(saved), after: () => {} };
  const writes: Request[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    if (request.url.startsWith("https://graph.microsoft.com/v1.0/me/planner/tasks?")) {
      return Response.json({ value: [selected, relative] });
    }
    if (request.url.startsWith("https://graph.microsoft.com/v1.0/me/planner/plans?")) {
      return Response.json({ value: [{ id: selected.planId, title: "Launch", createdDateTime: null }] });
    }
    if (request.url.startsWith("https://graph.microsoft.com/v1.0/planner/plans/" + selected.planId + "/buckets?")) {
      return Response.json({ value: [previous, reference] });
    }
    calls.push(request);
    assert.equal(request.redirect, "manual");
    if (request.method === "PATCH") {
      writes.push(request);
      const receipt = behavior.receipt();
      behavior.after();
      return receipt;
    }
    assert.equal(request.method, "GET");
    switch (request.url) {
      case bucketRoot + task: return Response.json(writes.length ? saved : previous);
      case bucketRoot + anchor: return Response.json(reference);
      case origin + task: return Response.json(selected);
      case origin + anchor: return Response.json(relative);
      case origin + task + format: return Response.json(writes.length ? saved : previous);
      case origin + anchor + format: return Response.json(reference);
      default: assert.fail("unexpected selector");
    }
  });
  const items = column ? (await reader.read(grant, "tasks.planner.buckets", {
    plannerPlanId: (await reader.read(grant, "tasks.planner.plans", {})).items[0]?.id,
  })).items : (await reader.read(grant, "tasks.planner.assigned", {})).items;
  const plannerTaskId = items[0]?.id;
  const anchorId = items[1]?.id;
  const args = step ? { plannerTaskId, stepTitle: "Measure", isChecked: true } :
    { [column ? "plannerBucketId" : "plannerTaskId"]: plannerTaskId, anchorId, position: after ? "after" : "before" };
  const action = (override: Row = {}, allowed = grant) => entry.plan(allowed, { ...args, ...override }, reader);
  return { action, selected, relative, previous, reference, saved, grant, writes, calls, behavior, plannerTaskId,
    expected: step ? { checklist: { [key]: { "@odata.type": "microsoft.graph.plannerChecklistItem", isChecked: true } } } :
      { [field]: after ? "middle !" : " middle!" } };
}

for (const name of Object.keys(views) as Action[]) {
  test(name + " binds exact protected tasks, conditional payload and verified result", async t => {
    const { action, calls, expected, writes } = await fixture(t, name, name === "moveInProgress");
    const plan = action();
    const review = await plan.review();
    assert.ok(review.target && review.expiresAt && review.expiresAt > Date.now());
    assert.doesNotMatch(JSON.stringify(review), /ref_|original|middle|00000000|TTTTTTTT|AAAAAAA/);
    assert.match(JSON.stringify(review.fields), /Prepare.*(?:Submit|Measure).*notifications/);
    if (name === "moveUnassigned") assert.match(JSON.stringify(review), /future assignees/);
    const send = plan.prepare(review, "synthetic");
    assert.deepEqual(await send(), { status: "Completed" });
    const [request] = writes;
    assert.ok(request && writes.length === 1);
    assert.equal(request.url, name === "moveBucket" ? bucketRoot + task : origin + task + "/" + views[name]);
    assert.equal(request.headers.get("If-Match"), 'W/"original"');
    assert.equal(request.headers.get("Prefer"), "return=representation");
    assert.deepEqual(await request.json(), expected);
    assert.equal(calls.length, name === "checkStep" || name === "moveBucket" ? 7 : 13);
    await assert.rejects(send());
    assert.throws(() => plan.prepare(review, "synthetic"));
    assert.equal(writes.length, 1);
  });
}

test("Planner selectors and reviewed change cannot be widened or reauthorized by scope", async t => {
  const { action, grant, calls, plannerTaskId } = await fixture(t, "moveInBucket");
  for (const input of [{ plannerTaskId: task }, { anchorId: anchor }, { position: "first" }, { orderHint: "x" }]) {
    assert.throws(() => action(input));
  }
  assert.throws(() => defineChange({ plannerAction: "checkStep", path: "/planner/tasks" } as never));
  assert.throws(() => action({}, { ...grant, rights: grant.rights.filter(r => !r.id.endsWith(".moveInBucket")) }));
  await assert.rejects(action({}, { ...grant, rights: grant.rights.filter(r => r.effect === "write") }).review());
  await assert.rejects(action({ anchorId: plannerTaskId }).review());
  assert.equal(calls.length, 0);
  const plan = action();
  const review = await plan.review();
  assert.throws(() => plan.prepare({ ...review, fields: [] }, "synthetic"));
  const again = await plan.review();
  grant.rights = grant.rights.filter(r => r.effect === "write");
  assert.throws(() => plan.prepare(again, "synthetic"));
});

for (const name of ["moveInBucket", "moveInProgress", "moveUnassigned"] as const) {
  test(name + " refuses unrelated columns and stale anchors", async t => {
    const { action, relative, reference, writes } = await fixture(t, name);
    const saved = structuredClone(relative);
    relative.planId = "Q".repeat(28);
    await assert.rejects(action().review());
    Object.assign(relative, saved, { bucketId: "C".repeat(28), percentComplete: 100, assignments: { [key]: {} } });
    await assert.rejects(action().review());
    Object.assign(relative, saved);
    if (name === "moveUnassigned") {
      reference.orderHintsByAssignee = { [key]: "a" };
      await assert.rejects(action().review());
      reference.orderHintsByAssignee = {};
    }
    const plan = action();
    const review = await plan.review();
    reference["@odata.etag"] = '"stale"';
    assert.deepEqual(await plan.prepare(review, "synthetic")(), { status: "Rejected", conflict: true });
    assert.equal(writes.length, 0);
  });
}

test("only the unique current step can change under the reviewed details version", async t => {
  const { action, previous, writes } = await fixture(t, "checkStep");
  assert.throws(() => action({ key }));
  await assert.rejects(action({ stepTitle: "Count" }).review());
  await assert.rejects(action({ stepTitle: "measure" }).review());
  assert.throws(() => action({ stepTitle: "https://invalid.example" }));
  for (const checklist of [{ ...existing, [other]: { title: "MEASURE", isChecked: false } },
    { raw: existing[key] }, { [key]: { title: "Measure", isChecked: 0 } }]) {
    previous.checklist = checklist;
    await assert.rejects(action().review());
  }
  previous.checklist = existing;
  const plan = action();
  const review = await plan.review();
  previous["@odata.etag"] = '"changed"';
  assert.deepEqual(await plan.prepare(review, "synthetic")(), { status: "Rejected", conflict: true });
  assert.equal(writes.length, 0);
});

for (const failure of ["missing", "empty", "conflict", "tag", "identity", "direction", "anchor", "reread", "step"]) {
  test("never replay an uncertain Planner effect after " + failure, async t => {
    const { action, behavior, relative, saved, writes } = await fixture(t, failure === "step" ? "checkStep" : "moveInBucket");
    switch (failure) {
      case "missing": behavior.receipt = () => { throw new Error("response lost"); }; break;
      case "empty": behavior.receipt = () => new Response(null, { status: 204 }); break;
      case "conflict": behavior.receipt = () => new Response(null, { status: 412 }); break;
      case "tag": saved["@odata.etag"] = 'W/"original"'; break;
      case "identity": saved.id = anchor; break;
      case "direction": saved.orderHint = "z"; break;
      case "anchor": behavior.after = () => { relative.title = "Changed"; }; break;
      case "reread": behavior.after = () => { saved.orderHint = "b"; }; break;
      case "step": saved.checklist = { [key]: { title: "Measure", isChecked: true } }; break;
    }
    const plan = action();
    const send = plan.prepare(await plan.review(), "synthetic");
    assert.deepEqual(await send(), failure === "conflict" ? { status: "Rejected", conflict: true } : { status: "Unknown" });
    await assert.rejects(send());
    assert.equal(writes.length, 1);
  });
}

test("bucket columns require two distinct protected buckets in one plan and the original plan read", async t => {
  const { action, grant, previous, reference, writes, plannerTaskId } = await fixture(t, "moveBucket");
  assert.throws(() => action({ plannerBucketId: task }));
  assert.throws(() => action({ name: "Rename" }));
  await assert.rejects(action({ anchorId: plannerTaskId }).review());
  await assert.rejects(action({}, { ...grant, rights: grant.rights.filter(r => r.id !== "tasks.planner.plans") }).review());
  reference.planId = "Q".repeat(28);
  await assert.rejects(action().review());
  reference.planId = previous.planId;
  const plan = action();
  const review = await plan.review();
  reference.name = "Changed";
  assert.deepEqual(await plan.prepare(review, "synthetic")(), { status: "Rejected", conflict: true });
  assert.equal(writes.length, 0);
});

for (const drift of ["anchor", "plan", "rename", "sameSide"]) {
  test("bucket receipt cannot prove ordering after drift in " + drift, async t => {
    const { action, reference, saved, behavior, writes } = await fixture(t, "moveBucket");
    if (drift === "anchor") behavior.after = () => { reference.orderHint = "z"; };
    if (drift === "plan") saved.planId = "Q".repeat(28);
    if (drift === "rename") saved.name = "Changed";
    if (drift === "sameSide") saved.orderHint = "z";
    const plan = action();
    assert.deepEqual(await plan.prepare(await plan.review(), "synthetic")(), { status: "Unknown" });
    assert.equal(writes.length, 1);
  });
}

test("Planner order authorization binds the actual reference issuer and account through dispatch", async t => {
  const { action, grant, calls, writes } = await fixture(t, "moveInBucket");
  const rights = grant.rights;
  const assigned = "tasks.planner.assigned";
  // A different valid Planner task issuer stays selected for every case.
  assert.ok(rights.some(r => r.id === "tasks.planner.myDay"));
  for (const patch of [{ revision: "obsolete" }, { limits: "obsolete" }, { scopes: ["Tasks.ReadWrite"] },
    { effect: "write" as const }]) {
    const altered = rights.map(r => r.id === assigned ? { ...r, ...patch } : r);
    await assert.rejects(action({}, { ...grant, rights: altered }).review(), { code: "unavailable" });
  }
  for (const identity of [{ ...grant.identity, tid: "other" }, { ...grant.identity, oid: "other" }]) {
    await assert.rejects(action({}, { ...grant, identity }).review());
  }
  assert.equal(calls.length, 0);
  const plan = action();
  const start = plan.prepare(await plan.review(), "synthetic");
  const readsBeforeRevocation = calls.length;
  grant.rights = rights.filter(r => r.id !== assigned);
  await assert.rejects(start(), { code: "unavailable" });
  assert.equal(calls.length, readsBeforeRevocation);
  assert.equal(writes.length, 0);
});
