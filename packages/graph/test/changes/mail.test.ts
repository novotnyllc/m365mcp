import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { changes, disableRule } from "../../src/changes/mail.ts";
import { reads } from "../../src/reads/mail.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../../src/transport.ts";

type Row = Record<string, unknown>;
type Target = { producer: string; arg: string; current: Row; select: string };
type Case = { op: string; scope: string; path: string; body: Row; method: "POST" | "PATCH"; target?: Target };
const folder = {
  producer: "mail.folders.targets", arg: "folderId", select: "id,displayName",
  current: { id: "F=", displayName: "Travel", wellKnownName: null },
};
const message = {
  producer: "mail.messages.targets", arg: "messageId", select: "id,subject,categories,flag",
  current: { id: "M=", subject: "Plan", categories: ["Travel"], flag: { flagStatus: "notFlagged" } },
};
const rule = {
  producer: "mail.rules.get", arg: "ruleId", select: "id,displayName,isEnabled,isReadOnly,hasError",
  current: { id: "R=", displayName: "Receipts", sequence: 3, isEnabled: true, hasError: false, isReadOnly: false },
};
const mail = "Mail.ReadWrite";
const settings = "MailboxSettings.ReadWrite";
const cases: Case[] = [
  { op: "mail.folders.create", method: "POST", scope: mail, path: "v1.0/me/mailFolders", body: { displayName: "Personal" } },
  { op: "mail.folders.createChild", method: "POST", scope: mail, path: "beta/me/mailFolders/F%3D/childFolders",
    body: { displayName: "Expenses" }, target: folder },
  { op: "mail.folders.rename", method: "PATCH", scope: mail, path: "beta/me/mailFolders/F%3D",
    body: { displayName: "Itineraries" }, target: folder },
  { op: "mail.categories.create", method: "POST", scope: settings, path: "v1.0/me/outlook/masterCategories",
    body: { displayName: "Personal", color: "preset0" } },
  { op: "mail.categories.recolor", method: "PATCH", scope: settings, path: "v1.0/me/outlook/masterCategories/C%3D",
    body: { color: "preset24" }, target: { producer: "mail.categories.get", arg: "categoryId", select: "id,displayName,color",
      current: { id: "C=", displayName: "Personal", color: "preset0" } } },
  { op: "mail.notes.rename", method: "PATCH", scope: "ShortNotes.ReadWrite", path: "v1.0/me/notes/N%3D",
    body: { subject: "Conference" }, target: { producer: "mail.notes.get", arg: "noteId", select: "id,subject",
      current: { id: "N=", subject: "Trip", createdDateTime: null, lastModifiedDateTime: null, categories: [], hasAttachments: true } } },
  { op: "mail.messages.organize", method: "PATCH", scope: mail, path: "beta/me/messages/M%3D",
    body: { categories: [], flag: { flagStatus: "flagged" } }, target: message },
  { op: "mail.rules.disable", method: "PATCH", scope: settings, path: "v1.0/me/mailFolders/inbox/messageRules/R%3D",
    body: { isEnabled: false }, target: rule },
];

function contract(op: string) {
  const entry = [...changes, disableRule].find(item => item.operation.op === op);
  assert.ok(entry);
  return entry;
}

async function fixture(t: TestContext, op: string, target?: Target) {
  const entry = contract(op);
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
    exec(query, ...params) { return db.prepare(query).all(...params); },
  }, reads);
  const upstream = target?.producer.endsWith(".get") ? target.producer.replace(/get$/, "list") :
    target?.producer === "mail.folders.childTargets" ? "mail.folders.targets" : undefined;
  const grant: GraphGrant = {
    identity: { tid: "t", oid: "o" }, clientId: "client", lineage: "one", generation: 1, revision: 1, rev: "current",
    rights: [entry.right, ...reads.filter(r => r.right.id === target?.producer || r.right.id === upstream).map(r => r.right)],
    policyVersion: "p", recheck() {}, async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const state = { ...target?.current, body: "PRIVATE", attachments: ["PRIVATE"], internetMessageHeaders: ["PRIVATE"] };
  let issuing = true;
  let listing = !!upstream;
  const answers: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    if (issuing) {
      assert.equal(request.method, "GET");
      if (listing) {
        const parent = { id: target?.current.parentFolderId, displayName: "Inbox", wellKnownName: "inbox" };
        return Response.json({ value: [upstream === "mail.folders.targets" ? parent : state] });
      }
      return Response.json(target?.producer.endsWith(".get") ? state : { value: [state] });
    }
    calls.push(request);
    if (request.method === "GET") return Response.json(state);
    const answer = answers.shift();
    if (!answer) throw Error("Lost reply");
    return answer;
  });
  const ref: Row = {};
  if (target) {
    const input = upstream ? { [target.arg]: (await reader.read(grant, upstream, {})).items[0]?.id } : {};
    listing = false;
    if (upstream && upstream !== "mail.folders.targets") {
      const body = cases.find(item => item.op === op)?.body;
      const bypass = entry.plan(grant, { ...input, ...body }, reader);
      await assert.rejects(bypass.review(), { code: "invalid_arguments" });
    }
    ref[target.arg] = (await reader.read(grant, target.producer, input)).items[0]?.id;
    assert.match(String(ref[target.arg]), /^ref_/);
  }
  issuing = false;
  if (upstream) {
    const reduced = { ...grant, rights: grant.rights.filter(r => r.id !== upstream) };
    const body = cases.find(item => item.op === op)?.body;
    await assert.rejects(entry.plan(reduced, { ...ref, ...body }, reader).review(), { code: "unavailable" });
    assert.equal(calls.length, 0);
  }
  return { calls, answers, state, entry, grant, ref, reader, plan: (body: Row) => entry.plan(grant, { ...ref, ...body }, reader) };
}

test("only the reviewed personal Mail changes are compiled", () => {
  assert.deepEqual([...changes, disableRule].map(c => c.right.id), cases.map(item => item.op));
  for (const change of changes) {
    assert.equal(change.right.effect, "write");
    assert.deepEqual(Object.keys(change.operation.label), ["en", "es", "ja"]);
    assert.equal(change.operation.args.additionalProperties, false);
    assert.doesNotMatch(change.transport.path, /send|reply|forward|messageRules/i);
  }
});

for (const { op, method, scope, path, body, target } of cases) {
  test(op + " binds its own grant, protected target, review and exact body", async t => {
    const { entry, calls, answers, grant, state, reader, plan, ref } = await fixture(t, op, target);
    assert.deepEqual(entry.right.scopes, [scope]);
    const input = { ...ref, ...body };
    assert.throws(() => entry.plan({ ...grant, rights: grant.rights.filter(r => r.id !== op) }, input, reader));
    for (const extra of ["account", "id", "body", "isHidden", "replyTo", "actions", "attachments", "isRead", "url"]) {
      assert.throws(() => plan({ ...body, [extra]: "unapproved" }), { code: "invalid_arguments" });
    }
    if (target) assert.throws(() => plan({ ...body, [target.arg]: target.current.id }), { code: "invalid_arguments" });
    assert.equal(calls.length, 0);
    const effect = plan(body);
    const review = await effect.review();
    assert.doesNotMatch(JSON.stringify(review), /PRIVATE|ref_/);
    assert.ok(review.target);
    if (target) {
      assert.match(JSON.stringify(review), /no atomic version check/);
      assert.ok(review.expiresAt);
      const url = new URL(calls[0]?.url ?? "");
      assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path.replace(/\/childFolders$/, ""));
      assert.deepEqual(Object.fromEntries(url.searchParams), { $select: target.select });
      const previous = { ...state };
      Object.assign(state, target === folder || target === rule || target.arg === "categoryId" ? { displayName: "Changed" } : { subject: "Changed" });
      assert.notDeepEqual(await effect.review(), review);
      assert.throws(() => effect.prepare(review, "synthetic"), { code: "unavailable" });
      Object.assign(state, previous);
      const check = plan(body);
      const approved = await check.review();
      const rights = grant.rights;
      grant.rights = [entry.right];
      assert.throws(() => check.prepare(approved, "synthetic"), { code: "unavailable" });
      grant.rights = rights;
    } else assert.equal(calls.length, 0);
    const ready = entry.plan(grant, effect.args, reader);
    const latest = await ready.review();
    assert.deepEqual(latest, review);
    const id = method === "PATCH" ? target?.current.id : "newId";
    const status = method === "PATCH" ? 200 : 201;
    answers.push(Response.json({ id, ...body, parentFolderId: "F=" }, { status }));
    const send = ready.prepare(latest, "synthetic");
    const pending = send();
    const request = calls.at(-1);
    assert.equal(request?.method, method);
    assert.equal(request.url, "https://graph.microsoft.com/" + path);
    assert.equal(request.redirect, "manual");
    assert.deepEqual(await request.json(), body);
    assert.deepEqual(await pending, { status: "Completed", id });
    assert.throws(() => ready.prepare(latest, "synthetic"));
    assert.equal(calls.filter(r => r.method !== "GET").length, 1);
  });
}

test("folder references check child creation results and cannot target a message", async t => {
  const child = { ...folder, producer: "mail.folders.childTargets", current: { ...folder.current, parentFolderId: "P=" } };
  const { calls, answers, plan, grant, reader, ref } = await fixture(t, "mail.folders.createChild", child);
  const change = contract("mail.messages.organize");
  const wrong = change.plan({ ...grant, rights: [...grant.rights, change.right] },
    { messageId: ref.folderId, categories: [] }, reader);
  await assert.rejects(wrong.review(), { code: "invalid_arguments" });
  assert.equal(calls.length, 0);
  const result = { id: "new", displayName: "Trips", parentFolderId: "F=" };
  answers.push(Response.json({ ...result, parentFolderId: "other" }, { status: 201 }),
    Response.json(result, { status: 200 }));
  for (let i = 0; i < 2; i++) {
    const step = plan({ displayName: result.displayName });
    assert.deepEqual(await step.prepare(await step.review(), "synthetic")(), { status: "Unknown" });
  }
  assert.equal(calls.filter(r => r.method === "POST").length, 2);
});

test("organizing a message leaves omitted fields alone and refuses to drop an existing flag schedule", async t => {
  const { state, calls, answers, plan } = await fixture(t, "mail.messages.organize", message);
  for (const invalid of [{}, { categories: ["a", "a"] }, { categories: [""] }, { flag: { flagStatus: "complete" } },
    { flag: { flagStatus: "flagged", dueDateTime: {} } }, { subject: "Edit existing draft" }]) assert.throws(() => plan(invalid));
  Object.assign(state, { flag: { flagStatus: "flagged", dueDateTime: { dateTime: "2026-01-03T00:00:00" } } });
  await assert.rejects(plan({ flag: { flagStatus: "notFlagged" } }).review());
  for (const patch of [{ categories: ["Trips"] }, { flag: { flagStatus: "flagged" } }]) {
    const step = plan(patch);
    answers.push(Response.json({ id: message.current.id, ...patch }));
    assert.equal((await step.prepare(await step.review(), "synthetic")()).status, "Completed");
    assert.deepEqual(await calls.at(-1)?.json(), patch);
    Object.assign(state, { flag: { flagStatus: "notFlagged" } });
  }
});

test("rule approval can only turn off an enabled Inbox rule and cannot assert success on a contradictory result", async t => {
  const { calls, answers, plan, state } = await fixture(t, "mail.rules.disable", rule);
  const off = { isEnabled: false };
  for (const wrong of [{}, { isEnabled: true }, { isEnabled: 0 }, { isEnabled: "false" },
    { ...off, sequence: 1 }, { ...off, actions: { forwardTo: [] } }, { ...off, conditions: {} }]) {
    assert.throws(() => plan(wrong), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  for (const displayName of ["", "   ", "\u200b", "Rule\u202e", "Name\nOther", "a".repeat(256)]) {
    Object.assign(state, { displayName });
    await assert.rejects(plan(off).review(), { code: "unavailable" });
  }
  Object.assign(state, { displayName: "領収書" });
  const effect = plan(off);
  const approved = await effect.review();
  assert.deepEqual(approved.fields.filter(field => /isEnabled/.test(field.label)), [
    { label: "Current isEnabled", value: "true" }, { label: "New isEnabled", value: "false" },
  ]);
  Object.assign(state, off);
  await assert.rejects(effect.review(), { code: "unavailable" });
  assert.throws(() => effect.prepare(approved, "synthetic"), { code: "unavailable" });
  Object.assign(state, { isEnabled: true });
  const ready = plan(off);
  answers.push(Response.json(state));
  assert.deepEqual(await ready.prepare(await ready.review(), "synthetic")(), { status: "Unknown" });
  assert.equal(calls.filter(c => c.method === "PATCH").length, 1);
});
