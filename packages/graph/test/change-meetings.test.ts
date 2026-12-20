import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { changes, heldChanges } from "../src/changes/meetings.ts";
import { reads } from "../src/reads/meetings.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";

const meetingId = "MSo1N2Y5ZGFjYy03MWJm_A==";
const oid = "00000000-0000-4000-8000-0000000000aa";
function change(op: string) {
  const found = changes.find(c => c.operation.op === op);
  assert.ok(found, op);
  return found;
}
const create = change("meetings.online.create");
const options = change("meetings.online.options");
const when = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };
const organizer = { organizer: { identity: { user: { id: oid.toUpperCase() } } }, attendees: [] };
const meeting = { id: meetingId, subject: "Plan", startDateTime: "2030-02-04T09:00:00.0000000Z", endDateTime: "2030-02-04T10:00:00Z",
  participants: organizer, allowRecording: true, allowTranscription: true, recordAutomatically: false, allowedPresenters: "everyone",
  joinWebUrl: "https://teams.example/join" };

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) { const key = String(records.size + 1).padStart(30, "a"); records.set(key, data); return key; },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid }, clientId: "client", lineage: "test", generation: 1, revision: 1, rev: "current",
    policyVersion: "v1", rights: [...reads.map(r => r.right), ...changes.map(c => c.right)], recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: { method: string; url: string; body: string | null }[] = [];
  let respond: (request: Request) => Response = () => Response.json({});
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push({ method: request.method, url: request.url, body: request.body ? await request.clone().text() : null });
    return respond(request);
  });
  async function meetingRef(row = meeting) {
    respond = () => Response.json({ value: [{ ...row, joinMeetingIdSettings: { joinMeetingId: "1", passcode: "secret" } }] });
    const page = await reader.read(grant, "meetings.online.find", { joinMeetingId: "1" });
    return String(page.items[0]?.id);
  }
  return { reader, grant, calls, meetingRef, set: (f: typeof respond) => { respond = f; } };
}

test("creating a standalone meeting sends only subject and UTC times and verifies the created meeting", async t => {
  const { reader, grant, calls, set } = fixture(t);
  const plan = create.plan(grant, { subject: "Plan", ...when }, reader);
  const review = await plan.review();
  assert.deepEqual(review.fields.map(f => f.label), ["Action", "Subject", "Time in UTC", "Other options", "Calendar", "Invitations"]);
  assert.equal(review.fields.find(f => f.label === "Other options")?.value, "Not set by this request");
  assert.equal(review.fields.find(f => f.label === "Invitations")?.value, "None");
  assert.equal(calls.length, 0);
  set(() => Response.json({ ...meeting, id: "Created_1" }, { status: 201 }));
  assert.equal((await plan.prepare(review, "token")()).status, "Completed");
  assert.deepEqual(calls.at(-1), { method: "POST", url: "https://graph.microsoft.com/v1.0/me/onlineMeetings",
    body: JSON.stringify({ subject: "Plan", ...when }) });
  for (const reply of [Response.json({ ...meeting, subject: "Other" }, { status: 201 }),
    Response.json({ ...meeting, participants: { ...organizer, attendees: [{ upn: "x" }] } }, { status: 201 }),
    Response.json({ ...meeting, participants: { organizer: { identity: { user: { id: "someone" } } }, attendees: [] } }, { status: 201 }),
    Response.json({ ...meeting, participants: { organizer: organizer.organizer } }, { status: 201 }),
    Response.json({ ...meeting, participants: { ...organizer, attendees: null } }, { status: 201 }),
    Response.json({ ...meeting, participants: { ...organizer, attendees: {} } }, { status: 201 }),
    Response.json({ ...meeting, participants: undefined }, { status: 201 })]) {
    const again = create.plan(grant, { subject: "Plan", ...when }, reader);
    set(() => reply);
    assert.deepEqual(await again.prepare(await again.review(), "token")(), { status: "Unknown" });
  }
  const denied = create.plan(grant, { subject: "Plan", ...when }, reader);
  set(() => new Response(null, { status: 403 }));
  assert.deepEqual(await denied.prepare(await denied.review(), "token")(), { status: "Rejected" });
  for (const input of [{ subject: "Plan", startDateTime: when.endDateTime, endDateTime: when.startDateTime },
    { subject: "Plan", startDateTime: when.startDateTime, endDateTime: "2030-02-06T10:00:00Z" },
    { subject: "Plan", startDateTime: "2030-02-04T09:00:00+01:00", endDateTime: when.endDateTime },
    { subject: "Plan", ...when, participants: { attendees: [] } }, { subject: " ", ...when }, { ...when }]) {
    assert.throws(() => create.plan(grant, input, reader), { code: "invalid_arguments" }, JSON.stringify(input));
  }
  const once = create.plan(grant, { subject: "Plan", ...when }, reader);
  const approved = await once.review();
  assert.throws(() => once.prepare({ ...approved, fields: [] }, "token"));
});

test("meeting options change only for the verified organizer and only the approved options", async t => {
  const { reader, grant, calls, meetingRef, set } = fixture(t);
  const ref = await meetingRef();
  set(() => Response.json(meeting));
  const plan = options.plan(grant, { meetingId: ref, allowRecording: false, allowedPresenters: "organizer" }, reader);
  const review = await plan.review();
  const get = new URL(calls.at(-1)?.url ?? "");
  assert.equal(get.pathname, "/v1.0/me/onlineMeetings/" + encodeURIComponent(meetingId));
  assert.equal(get.searchParams.get("$select"),
    "id,subject,startDateTime,endDateTime,participants,allowRecording,allowTranscription,recordAutomatically,allowedPresenters");
  assert.deepEqual(review.fields.slice(-5), [{ label: "allowRecording", value: "true → false" },
    { label: "allowRecording in progress", value: "Applies" },
    { label: "allowedPresenters", value: "\"everyone\" → \"organizer\"" },
    { label: "allowedPresenters in progress", value: "Applies" },
    { label: "Concurrency", value: "A simultaneous change after the final check may be lost. There is no atomic version check." }]);
  assert.doesNotMatch(JSON.stringify(review), /teams\.example/);
  set(() => Response.json({ ...meeting, allowRecording: false, allowedPresenters: "organizer" }));
  assert.deepEqual(await plan.prepare(review, "token")(), { status: "Completed" });
  assert.deepEqual(calls.at(-1), { method: "PATCH", url: "https://graph.microsoft.com/v1.0/me/onlineMeetings/" + encodeURIComponent(meetingId),
    body: JSON.stringify({ allowRecording: false, allowedPresenters: "organizer" }) });
  set(() => Response.json({ ...meeting, participants: { organizer: { identity: { user: { id: "someone-else" } } } } }));
  await assert.rejects(options.plan(grant, { meetingId: ref, allowRecording: false }, reader).review(), { code: "unavailable" });
  set(() => Response.json(meeting));
  await assert.rejects(options.plan(grant, { meetingId: ref, allowRecording: true }, reader).review(), { code: "unavailable" });
  for (const input of [{ meetingId: ref }, { meetingId, allowRecording: false }, { meetingId: ref, subject: "New" },
    { meetingId: ref, startDateTime: when.startDateTime }, { meetingId: ref, allowedPresenters: "roleIsPresenter" }]) {
    assert.throws(() => options.plan(grant, input, reader), { code: "invalid_arguments" }, JSON.stringify(input));
  }
  const other = { ...grant, rights: grant.rights.filter(r => r.id !== "meetings.online.options") };
  assert.throws(() => options.plan(other, { meetingId: ref, allowRecording: false }, reader), { code: "unavailable" });
});

test("only creation and option changes exist; schedule edits, deletion and notifications are absent", () => {
  assert.deepEqual(changes.map(c => [c.operation.op, c.transport.method, c.transport.path, c.right.scopes[0]]), [
    ["meetings.online.create", "POST", "/me/onlineMeetings", "OnlineMeetings.ReadWrite"],
    ["meetings.online.options", "PATCH", "/me/onlineMeetings/{onlineMeeting-id}", "OnlineMeetings.ReadWrite"],
  ]);
  for (const c of changes) {
    assert.equal(c.transport.effect, "write");
    assert.ok(c.operation.label.en && c.operation.label.es && c.operation.label.ja);
    const p = JSON.parse(c.transport.preconditions);
    assert.equal(p.calendar, "none");
    assert.ok(!p.fields.some((f: string) => ["participants", "attendees", "startDateTime", "endDateTime", "subject"].includes(f)) ||
      c.operation.op === "meetings.online.create");
  }
  assert.deepEqual(JSON.parse(create.transport.preconditions).fields, ["subject", "startDateTime", "endDateTime"]);
  assert.deepEqual(JSON.parse(create.transport.preconditions).sealedResult,
    { kind: "meetings.online", consumer: "meetings.online.get", lifetime: 600_000 });
  assert.equal(JSON.parse(options.transport.preconditions).sealedResult, undefined);
  assert.match(create.operation.result, /id\?:string/);
  assert.doesNotMatch(options.operation.result, /id\?/);
});
test("a verified creation returns a short-lived sealed reference usable only by the meeting lookup", async t => {
  const { reader, grant, calls, set } = fixture(t);
  const plan = create.plan(grant, { subject: "Plan", ...when }, reader);
  const review = await plan.review();
  set(() => Response.json({ ...meeting, id: "Created_1" }, { status: 201 }));
  const before = Date.now();
  const outcome = await plan.prepare(review, "token")();
  assert.equal(outcome.status, "Completed");
  assert.match(String(outcome.id), /^ref_[A-Za-z0-9_-]+\.[A-Za-z0-9_-]{22}$/);
  assert.ok(outcome.referenceExpiresAt && outcome.referenceExpiresAt >= before + 599_000 && outcome.referenceExpiresAt <= Date.now() + 600_000);
  assert.doesNotMatch(JSON.stringify(outcome), /Created_1|teams\.example/);
  set(() => Response.json({ ...meeting, id: "Created_1" }));
  const read = await reader.read(grant, "meetings.online.get", { meetingId: outcome.id });
  assert.equal(new URL(calls.at(-1)?.url ?? "").pathname, "/v1.0/me/onlineMeetings/Created_1");
  assert.equal(read.items.length, 1);
  const count = calls.length;
  for (const op of ["meetings.recordings.list", "meetings.transcripts.list", "meetings.attendance.reports"]) {
    await assert.rejects(reader.read(grant, op, { meetingId: outcome.id }), { code: "invalid_arguments" }, op);
  }
  await assert.rejects(options.plan(grant, { meetingId: String(outcome.id), allowRecording: false }, reader).review(),
    { code: "invalid_arguments" });
  assert.equal(calls.length, count);
});

test("creation without the lookup rights, or with an unverified reply, returns no reference", async t => {
  const { reader, grant, set } = fixture(t);
  const limited = { ...grant, rights: grant.rights.filter(r => r.id !== "meetings.online.find") };
  const plan = create.plan(limited, { subject: "Plan", ...when }, reader);
  const review = await plan.review();
  set(() => Response.json({ ...meeting, id: "Created_2" }, { status: 201 }));
  assert.deepEqual(await plan.prepare(review, "token")(), { status: "Completed" });
  const unverified = create.plan(grant, { subject: "Plan", ...when }, reader);
  const approved = await unverified.review();
  set(() => Response.json({ ...meeting, id: "Created_3", participants: { organizer: organizer.organizer } }, { status: 201 }));
  assert.deepEqual(await unverified.prepare(approved, "token")(), { status: "Unknown" });
});
test("create or reuse by external ID sends the chosen ID and never reports a differing existing meeting as done", async t => {
  const reuse = heldChanges[0];
  assert.ok(reuse && reuse.operation.op === "meetings.online.createOrGet");
  assert.equal(changes.some(c => c.operation.op === reuse.operation.op), false);
  const { reader, grant: base, calls, set } = fixture(t);
  const grant = { ...base, rights: [...base.rights, reuse.right] };
  const input = { externalId: "planning-2030-02-04", subject: "Plan", ...when };
  const row = { ...meeting, id: "Reused_1", externalId: input.externalId };
  const run = async (reply: Response) => {
    const plan = reuse.plan(grant, input, reader);
    const review = await plan.review();
    set(() => reply);
    return { review, outcome: await plan.prepare(review, "token")() };
  };
  const created = await run(Response.json(row, { status: 201 }));
  assert.deepEqual(created.outcome, { status: "Completed" });
  assert.deepEqual(created.review.fields.slice(1, 3).map(f => f.label), ["External ID", "If it exists"]);
  assert.deepEqual(calls.at(-1), { method: "POST", url: "https://graph.microsoft.com/v1.0/me/onlineMeetings/createOrGet",
    body: JSON.stringify(input) });
  assert.deepEqual((await run(Response.json(row))).outcome, { status: "Completed" });
  assert.deepEqual((await run(Response.json({ ...row, subject: "Older plan" }))).outcome, { status: "Rejected", conflict: true });
  assert.deepEqual((await run(Response.json({ ...row, subject: "Older plan" }, { status: 201 }))).outcome, { status: "Unknown" });
  assert.deepEqual((await run(Response.json({ ...row, externalId: "other" }))).outcome, { status: "Unknown" });
  assert.deepEqual((await run(Response.json({ ...row, participants: { organizer: organizer.organizer } }))).outcome,
    { status: "Rejected", conflict: true });
  assert.deepEqual((await run(Response.json({ ...row, participants: { organizer: organizer.organizer } }, { status: 201 }))).outcome,
    { status: "Unknown" });
  for (const bad of [{ ...input, externalId: "has space" }, { ...input, externalId: "" }, { ...input, externalId: "x".repeat(129) },
    { subject: "Plan", ...when }]) {
    assert.throws(() => reuse.plan(grant, bad, reader), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  assert.equal(reuse.plan(grant, input, reader).lock, reuse.plan(grant, { ...input, subject: "Other" }, reader).lock);
  assert.doesNotMatch(reuse.operation.result, /id\?/);
  assert.equal(JSON.parse(reuse.transport.preconditions).sealedResult, undefined);
});
test("option changes disclose documented in-progress effects and make no notification promise", async t => {
  const { reader, grant, meetingRef, set } = fixture(t);
  const ref = await meetingRef();
  set(() => Response.json(meeting));
  const review = await options.plan(grant, { meetingId: ref, recordAutomatically: true, allowTranscription: false }, reader).review();
  assert.deepEqual(review.fields.filter(f => f.label.endsWith(" in progress")), [
    { label: "allowTranscription in progress", value: "Applies" },
    { label: "recordAutomatically in progress", value: "Does not apply" },
  ]);
  assert.equal(options.right.revision, "2");
  assert.doesNotMatch(options.right.description + options.guidance.consequence, /No one is notified/);
  assert.match(options.guidance.consequence, /does not say whether participants are notified/);
});
