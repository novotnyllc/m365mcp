import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { changes } from "../../src/changes/calendar.ts";
import { reads } from "../../src/reads/calendar.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const base = "https://graph.microsoft.com/v1.0/me/calendar";
const calendar = {
  id: "Calendar=", name: "Personal", color: "auto", owner: { address: "owner@example.org" }, changeKey: "Version1",
  canEdit: true, canShare: true, isDefaultCalendar: true, isSharedWithMe: false,
};
const dates = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };
const appointment = { subject: "Review", ...dates };
const times = { start: { dateTime: "2030-02-04T09:00:00", timeZone: "UTC" },
  end: { dateTime: "2030-02-04T10:00:00", timeZone: "UTC" } };
const recipients = ["guest@example.org", "team@example.org"];
const attendees = recipients.map(address => ({ emailAddress: { address }, type: "required" }));
const occurrence = { id: "Event=", subject: "Review", ...times, attendees: [], type: "singleInstance",
  isOrganizer: true, isCancelled: false, isAllDay: false, recurrence: null };
const weekly = { pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday"], firstDayOfWeek: "sunday" },
  range: { type: "numbered", startDate: "2030-02-04", numberOfOccurrences: 3, recurrenceTimeZone: "UTC" } };

function change(action: string) {
  const item = changes.find(c => c.operation.op === "calendar." + action);
  assert.ok(item);
  return item;
}

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, recheck) {
      recheck();
      const key = String(store.size).padStart(24, "0");
      store.set(key, value);
      return key;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "user" }, clientId: "client", lineage: "line", generation: 1,
    revision: 1, rev: "current", policyVersion: "policy", rights: [...reads, ...changes].map(c => c.right),
    recheck() {}, dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const response = replies.shift();
    assert.ok(response, "unexpected dispatch");
    return response;
  });
  const queue = (...rows: (object | Response)[]) => replies.push(...rows.map(row => row instanceof Response ? row : Response.json(row)));
  queue(calendar);
  const calendarId = (await reader.read(grant, "calendar.personal.default", {})).items[0]?.id;
  assert.ok(typeof calendarId === "string" && calendarId.startsWith("ref_"));
  calls.length = 0;
  function plan(action: string, input: object, authorization = grant) {
    return change(action).plan(authorization, { calendarId, ...input }, reader);
  }
  return { queue, calls, plan, grant, reader, calendarId };
}

test("appointment, single invitation and weekly invitation have distinct exact approved payloads", async t => {
  const { queue, calls, plan } = await fixture(t);
  for (const kind of ["appointment", "invite", "weekly"]) {
    const send = kind !== "appointment";
    const series = kind === "weekly";
    const action = send ? "invite" : "appointment";
    assert.equal(change(action).right.effect, send ? "send" : "write");
    const effect = plan(action, { ...appointment, ...(send && { attendees: recipients }), ...(series && { weeklyCount: 3 }) });
    const expected = { subject: "Review", ...times, attendees: send ? attendees : [], ...(series && { recurrence: weekly }) };
    queue(calendar, calendar, Response.json({ ...occurrence, ...expected, type: series ? "seriesMaster" : "singleInstance" }, { status: 201 }));
    const review = await effect.review();
    assert.equal(review.fields.filter(field => field.label === "Required attendee").length, send ? 2 : 0);
    assert.match(JSON.stringify(review.fields), series ? /3 occurrences/ : /Once/);
    assert.deepEqual(await effect.review(), review);
    const preflight = new URL(calls.at(-1)?.url ?? "");
    assert.equal(preflight.origin + preflight.pathname, base);
    assert.equal(preflight.searchParams.get("$select"), "id,name,owner,canEdit,canShare,isDefaultCalendar,isSharedWithMe,changeKey");
    const start = effect.prepare(review, "synthetic");
    assert.deepEqual(await start(), { status: "Completed" });
    const request = calls.at(-1);
    assert.ok(request);
    assert.equal(request.method, "POST");
    assert.equal(request.url, base + "/events");
    assert.equal(request.redirect, "manual");
    assert.deepEqual(await request.json(), expected);
    await assert.rejects(start());
    assert.throws(() => effect.prepare(review, "synthetic"));
  }
  assert.equal(calls.length, 9);
});

test("calendar send rights and recipients cannot be supplied through an appointment", async t => {
  const { plan, calls, grant, queue } = await fixture(t);
  const fake = { calendarAction: "appointment", path: "/me/events" } as const;
  assert.throws(() => defineChange(fake));
  assert.throws(() => plan("invite", { ...appointment, attendees: recipients },
    { ...grant, rights: grant.rights.filter(r => r.id !== "calendar.invite") }), { code: "unavailable" });
  for (const overrides of [{ attendees: recipients }, { weeklyCount: 1 }, { weeklyCount: 13 },
    { subject: "a\u202Eb" }, { calendarId: calendar.id }, { onlineMeeting: true }, { endDateTime: dates.startDateTime }])
    assert.throws(() => plan("appointment", { ...appointment, ...overrides }), { code: "invalid_arguments" });
  for (const invalid of [[], ["other"], ["x@example.org", "X@example.org"], ["a@example.org,b@example.org"]])
    assert.throws(() => plan("invite", { ...appointment, attendees: invalid }), { code: "invalid_arguments" });
  await assert.rejects(plan("appointment", appointment, { ...grant, generation: 2 }).review());
  assert.equal(calls.length, 0);
  for (const overrides of [{ id: "Other" }, { canShare: false }, { isSharedWithMe: true }, { isDefaultCalendar: false },
    { canEdit: false }, { changeKey: "" }, { owner: null }, { "@odata.nextLink": "extra" }]) {
    queue({ ...calendar, ...overrides });
    await assert.rejects(plan("appointment", appointment).review(), { code: "unavailable" });
  }
  queue(calendar);
  await assert.rejects(plan("invite", { ...appointment, attendees: [calendar.owner.address] }).review());
  assert.ok(calls.every(call => call.method === "GET"));
});

test("calendar changes, substituted invitation addresses and revoked proofs invalidate approval", async t => {
  const { plan, queue, grant, calls } = await fixture(t);
  const original = plan("invite", { ...appointment, attendees: recipients });
  queue(calendar, { ...calendar, changeKey: "new" }, calendar, calendar);
  const first = await original.review();
  await original.review();
  assert.throws(() => original.prepare(first, "synthetic"));
  const swapped = plan("invite", { ...appointment, attendees: ["elsewhere@example.org"] });
  await swapped.review();
  assert.throws(() => swapped.prepare(first, "synthetic"));
  const fresh = plan("invite", { ...appointment, attendees: recipients });
  const start = fresh.prepare(await fresh.review(), "synthetic");
  grant.rights = grant.rights.filter(r => r.id !== "calendar.personal.default");
  await assert.rejects(start());
  assert.equal(calls.length, 4);
});

test("ambiguous creation never confirms success or dispatches twice", async t => {
  const { plan, calls, queue } = await fixture(t);
  for (const reply of [Response.json({ ...occurrence, attendees }, { status: 201 }), new Response(null, { status: 302 }),
    new Response(null, { status: 503 })]) {
    queue(calendar, reply);
    const effect = plan("appointment", appointment);
    assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), { status: "Unknown" });
  }
  assert.equal(calls.filter(call => call.method === "POST").length, 3);
});
