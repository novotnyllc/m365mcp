import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { changes, reminderChanges } from "../../src/changes/calendar.ts";
import { reads, pendingCalendarReads } from "../../src/reads/calendar.ts";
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
  const item = [...changes, ...reminderChanges].find(c => c.operation.op === "calendar." + action);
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
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, [...reads, ...pendingCalendarReads]);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "user" }, clientId: "client", lineage: "line", generation: 1,
    revision: 1, rev: "current", policyVersion: "policy", rights: [...reads, ...pendingCalendarReads, ...changes, ...reminderChanges].map(c => c.right),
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

const personal = { ...occurrence, changeKey: "event-version", "@odata.etag": 'W/"EventVersion"', organizer: { emailAddress: calendar.owner },
  hideAttendees: false, isDraft: false, responseStatus: { response: "organizer" }, location: { displayName: "Garden" } };
const meeting = { ...personal, attendees: [
  { emailAddress: { address: recipients[0] }, type: "required" }, { emailAddress: { address: recipients[1] }, type: "optional" },
] };
const invitation = { ...meeting, isOrganizer: false, organizer: { emailAddress: { address: "host@example.org" } },
  responseStatus: { response: "notResponded" }, attendees: [{ emailAddress: calendar.owner, type: "required" }] };
const newDates = { startDateTime: "2030-02-04T11:00:00Z", endDateTime: "2030-02-04T12:00:00Z" };
const newTimes = { start: { dateTime: "2030-02-04T11:00:00", timeZone: "UTC" },
  end: { dateTime: "2030-02-04T12:00:00", timeZone: "UTC" } };
const exact = base + "/events/Event%3D";

async function existing(t: TestContext, source = "events") {
  const f = await fixture(t);
  f.queue({ value: [occurrence] });
  const page = await f.reader.read(f.grant, "calendar.personal." + source, source === "events" ? {} : dates);
  const eventId = page.items[0]?.id;
  assert.ok(typeof eventId === "string" && eventId.startsWith("ref_"));
  f.calls.length = 0;
  return { ...f, eventId };
}

test("attendee responses always notify the verified organizer and only acknowledge acceptance", async t => {
  const { queue, plan, calls, eventId } = await existing(t);
  for (const action of ["accept", "tentativelyAccept", "decline"]) {
    queue(calendar, invitation, new Response(null, { status: 202 }));
    const effect = plan(action, { eventId });
    const review = await effect.review();
    assert.equal(change(action).right.effect, "send");
    assert.deepEqual(review.fields.filter(row => row.label === "Notify"), [{ label: "Notify", value: "host@example.org" }]);
    assert.equal(review.fields.find(row => row.label === "Your role")?.value, "Attendee");
    assert.deepEqual(await effect.prepare(review, "synthetic")(), { status: "Accepted" });
    const request = calls.at(-1);
    assert.ok(request);
    assert.equal(request.method, "POST");
    assert.equal(request.url, exact + "/" + action);
    assert.equal(request.headers.get("If-Match"), personal["@odata.etag"]);
    assert.deepEqual(await request.json(), { sendResponse: true });
    assert.throws(() => plan(action, { eventId, sendResponse: false }));
  }
});

test("meeting updates and cancellation preserve the full audience for just the selected occurrence", async t => {
  const { queue, plan, calls, eventId } = await existing(t, "view");
  const instance = { ...meeting, type: "occurrence", seriesMasterId: "Series=", originalStart: dates.startDateTime };
  const exception = { ...instance, ...newTimes, type: "exception" };
  queue(calendar, instance, exception, calendar, exception, new Response(null, { status: 202 }));
  const effect = plan("rescheduleMeeting", { eventId, ...newDates });
  const first = await effect.review();
  const preflight = new URL(calls.at(-1)?.url ?? "");
  assert.equal(preflight.origin + preflight.pathname, exact);
  assert.equal(preflight.searchParams.get("$select"), "id,changeKey,subject,start,end,type,isAllDay,isCancelled,isDraft," +
    "hideAttendees,isOrganizer,organizer,attendees,responseStatus,location,seriesMasterId,originalStart,recurrence");
  assert.deepEqual(first.fields.filter(field => field.label === "Notify").map(f => f.value), recipients);
  assert.match(JSON.stringify(first.fields), /optional/);
  assert.match(JSON.stringify(first.fields), /Only this occurrence/);
  assert.deepEqual(await effect.prepare(first, "synthetic")(), { status: "Completed" });
  const update = calls.at(-1);
  assert.ok(update);
  assert.equal(update.method, "PATCH");
  assert.equal(update.url, exact);
  assert.equal(update.headers.get("If-Match"), personal["@odata.etag"]);
  assert.deepEqual(await update.json(), newTimes);
  const cancel = plan("cancel", { eventId });
  const second = await cancel.review();
  assert.equal(second.target, first.target);
  assert.match(JSON.stringify(second.fields), /Only this exception/);
  assert.deepEqual(second.fields.filter(field => field.label === "Notify").map(f => f.value), recipients);
  assert.deepEqual(await cancel.prepare(second, "synthetic")(), { status: "Accepted" });
  const request = calls.at(-1);
  assert.ok(request);
  assert.equal(request.url, exact + "/cancel");
  assert.deepEqual(await request.json(), {});
});

test("appointment edits require no recipients and delete never falls back to meeting cancellation", async t => {
  const { queue, plan, calls, eventId } = await existing(t);
  queue(calendar, personal, { ...personal, ...newTimes }, calendar, personal, new Response(null, { status: 204 }));
  const patch = plan("rescheduleAppointment", { eventId, ...newDates });
  const preview = await patch.review();
  assert.equal(preview.fields.find(f => f.label === "Notices")?.value, "None");
  assert.deepEqual(await patch.prepare(preview, "synthetic")(), { status: "Completed" });
  const remove = plan("deleteAppointment", { eventId });
  assert.deepEqual(await remove.prepare(await remove.review(), "synthetic")(), { status: "Accepted" });
  const request = calls.at(-1);
  assert.ok(request);
  assert.equal(request.url, exact);
  assert.equal(request.method, "DELETE");
  assert.equal(request.body, null);
  assert.equal(request.headers.get("If-Match"), personal["@odata.etag"]);
});

test("calendar notifications and deletions cannot exchange receipts or trust another URL", async t => {
  const { queue, plan, calls, eventId } = await existing(t);
  for (const [action, item, status] of [["deleteAppointment", personal, 204], ["decline", invitation, 202]] as const) {
    for (const response of [
      new Response(null, { status: status === 204 ? 202 : 204 }),
      new Response(null, { status, headers: { "Content-Length": "7" } }),
      Object.defineProperty(new Response(null, { status }), "url", { value: exact + "/other" }),
    ]) {
      queue(calendar, item, response);
      const effect = plan(action, { eventId });
      const run = effect.prepare(await effect.review(), "synthetic");
      assert.deepEqual(await run(), { status: "Unknown" });
      await assert.rejects(run());
    }
  }
  assert.deepEqual(calls.filter(call => call.method !== "GET").map(call => call.method),
    ["DELETE", "DELETE", "DELETE", "POST", "POST", "POST"]);
});

test("neither a role mismatch nor a hidden, incomplete or ambiguous audience permits dispatch", async t => {
  const { queue, plan, calls, eventId } = await existing(t);
  for (const [action, row] of [
    ["accept", meeting], ["cancel", invitation], ["deleteAppointment", meeting], ["rescheduleAppointment", meeting],
    ["rescheduleMeeting", personal], ["rescheduleMeeting", invitation], ["decline", { ...invitation, attendees }],
    ["tentativelyAccept", { ...invitation, isOrganizer: true }], ["cancel", { ...meeting, organizer: invitation.organizer }],
  ] as const) {
    queue(calendar, row);
    await assert.rejects(plan(action, { eventId, ...(action.startsWith("reschedule") && newDates) }).review());
  }
  for (const override of [{ id: "Other" }, { type: "seriesMaster" }, { type: "occurrence" }, { type: "exception" },
    { hideAttendees: true }, { isCancelled: true }, { isDraft: true }, { changeKey: null }, { "@odata.etag": "*" },
    { "attendees@odata.nextLink": "other" }, { "attendees@odata.count": 3 }, { attendees: [...attendees, ...attendees] }]) {
    queue(calendar, { ...meeting, ...override });
    await assert.rejects(plan("cancel", { eventId }).review());
  }
  assert.ok(calls.every(req => req.method === "GET"));
});

test("changed recipient, timing or version invalidates approval and a provider conflict stops the operation", async t => {
  const { queue, plan, calls, eventId } = await existing(t);
  for (const delta of [{ attendees: [attendees[0]] }, { ...newTimes }, { changeKey: "changed" }, { "@odata.etag": '"new"' }]) {
    queue(calendar, meeting, calendar, { ...meeting, ...delta });
    const edit = plan("cancel", { eventId });
    const initial = await edit.review();
    assert.notDeepEqual(await edit.review(), initial);
    assert.throws(() => edit.prepare(initial, "synthetic"));
  }
  assert.ok(calls.every(req => req.method === "GET"));
  queue(calendar, meeting, new Response(null, { status: 412 }));
  const effect = plan("cancel", { eventId });
  assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), { status: "Rejected", conflict: true });
  assert.equal(calls.filter(req => req.method === "POST").length, 1);
});

const other = { ...calendar, id: "Other=", name: "Workshops", isDefaultCalendar: false };
const namedPath = "https://graph.microsoft.com/v1.0/me/calendars/Other%3D";

async function namedFixture(t: TestContext) {
  const f = await fixture(t);
  f.queue({ value: [calendar, other, { ...other, id: "Another=" }] }, { value: [occurrence] });
  const calendars = await f.reader.read(f.grant, "calendar.personal.calendars", {});
  const calendarId = calendars.items[0]?.id;
  const otherId = calendars.items[1]?.id;
  assert.ok(typeof calendarId === "string" && typeof otherId === "string");
  const listed = await f.reader.read(f.grant, "calendar.personal.namedView", { calendarId, ...dates });
  const eventId = listed.items[0]?.id;
  assert.ok(typeof eventId === "string");
  f.calls.length = 0;
  return { ...f, selected: { calendarId, eventId }, otherId };
}

test("named calendar appointment and weekly invitation require separate authority and a current creator check", async t => {
  const { queue, plan, calls, selected, grant } = await namedFixture(t);
  const args = { ...appointment, calendarId: selected.calendarId };
  const requested = { ...args, attendees: recipients, weeklyCount: 3 };
  assert.throws(() => plan("named.appointment", requested), { code: "invalid_arguments" });
  assert.throws(() => plan("named.invite", requested, {
    ...grant, rights: grant.rights.filter(r => r.id !== "calendar.named.invite"),
  }), { code: "unavailable" });
  await assert.rejects(plan("named.appointment", appointment).review());
  await assert.rejects(plan("appointment", args).review());
  assert.equal(calls.length, 0);
  for (const change of [{ isDefaultCalendar: true }, { canShare: false }, { canEdit: false }, { isSharedWithMe: true },
    { id: calendar.id }, { owner: null }]) {
    queue({ ...other, ...change });
    await assert.rejects(plan("named.appointment", args).review());
  }
  assert.ok(calls.every(r => r.method === "GET"));
  for (const invite of [false, true]) {
    const effect = invite ? plan("named.invite", requested) : plan("named.appointment", args);
    const expected = { subject: appointment.subject, ...times, attendees: invite ? attendees : [], ...(invite && { recurrence: weekly }) };
    queue(other, Response.json({ ...occurrence, ...expected, type: invite ? "seriesMaster" : "singleInstance" }, { status: 201 }));
    const review = await effect.review();
    assert.deepEqual(review.fields[0], { label: "Other calendar", value: other.name });
    assert.doesNotMatch(JSON.stringify(review.fields), /default calendar/i);
    assert.equal(review.fields.filter(f => f.label === "Required attendee").length, invite ? 2 : 0);
    if (invite) assert.match(JSON.stringify(review.fields), /2030-02-04, 2030-02-11, 2030-02-18/);
    assert.equal(calls.at(-1)?.url.split("?")[0], namedPath);
    assert.deepEqual(await effect.prepare(review, "synthetic")(), { status: "Completed" });
    const request = calls.at(-1);
    assert.ok(request && request.method === "POST");
    assert.equal(request.url, namedPath + "/events");
    assert.deepEqual(await request.json(), expected);
  }
});

test("named occurrence changes bind calendar, event, preflight version, role and notice recipients", async t => {
  const { queue, plan, calls, selected, otherId } = await namedFixture(t);
  const item = namedPath + "/events/Event%3D";
  await assert.rejects(plan("named.cancel", { ...selected, calendarId: otherId }).review());
  await assert.rejects(plan("cancel", { eventId: selected.eventId }).review());
  assert.equal(calls.length, 0);
  for (const [action, current] of [["cancel", invitation], ["decline", meeting], ["deleteAppointment", meeting]] as const) {
    queue(other, current);
    await assert.rejects(plan("named." + action, selected).review());
  }
  const changed = plan("named.cancel", selected);
  queue(other, meeting, { ...other, changeKey: "new" }, meeting);
  const prior = await changed.review();
  await changed.review();
  assert.throws(() => changed.prepare(prior, "synthetic"));
  assert.ok(calls.every(r => r.method === "GET"));
  for (const action of ["accept", "decline", "tentativelyAccept", "cancel", "deleteAppointment", "rescheduleAppointment", "rescheduleMeeting"]) {
    const move = action.startsWith("reschedule");
    const remove = action === "deleteAppointment";
    const privateItem = remove || action === "rescheduleAppointment";
    const respond = !remove && !move && action !== "cancel";
    const event = { ...(privateItem ? personal : respond ? invitation : meeting),
      type: "occurrence", seriesMasterId: "Series=", originalStart: dates.startDateTime };
    queue(other, event, move ? { ...event, ...newTimes, type: "exception" } : new Response(null, { status: remove ? 204 : 202 }));
    const effect = plan("named." + action, { ...selected, ...(move && newDates) });
    const review = await effect.review();
    assert.equal(review.target, prior.target);
    assert.equal(calls.at(-2)?.url.split("?")[0], namedPath);
    assert.equal(calls.at(-1)?.url.split("?")[0], item);
    assert.match(JSON.stringify(review.fields), /Only this occurrence/);
    assert.deepEqual(review.fields.filter(f => f.label === "Notify").map(f => f.value),
      privateItem ? [] : respond ? ["host@example.org"] : recipients);
    assert.deepEqual(await effect.prepare(review, "synthetic")(), { status: move ? "Completed" : "Accepted" });
    const request = calls.at(-1);
    assert.ok(request);
    assert.equal(request.url, move || remove ? item : item + "/" + action);
    assert.equal(request.headers.get("If-Match"), personal["@odata.etag"]);
    assert.equal(request.method, move ? "PATCH" : remove ? "DELETE" : "POST");
    if (remove) assert.equal(request.body, null);
    else assert.deepEqual(await request.json(), move ? newTimes : respond ? { sendResponse: true } : {});
  }
});

async function occurrenceFixture(t: TestContext, named: boolean) {
  const f = await fixture(t);
  let calendarId = f.calendarId;
  if (named) {
    f.queue({ value: [other] });
    const listed = await f.reader.read(f.grant, "calendar.personal.calendars", {});
    const ref = listed.items[0]?.id;
    assert.ok(typeof ref === "string");
    calendarId = ref;
  }
  const series = { ...occurrence, id: "Series=", type: "seriesMaster", recurrence: weekly };
  const instance = { ...meeting, type: "occurrence", seriesMasterId: series.id, originalStart: dates.startDateTime };
  f.queue({ value: [series, { ...series, id: "Different=" }] }, { value: [instance] });
  const source = named ? { calendarId } : {};
  const events = await f.reader.read(f.grant, named ? "calendar.personal.namedEvents" : "calendar.personal.events", source);
  const eventId = events.items[0]?.id;
  const different = events.items[1]?.id;
  assert.ok(typeof eventId === "string" && typeof different === "string");
  const result = await f.reader.read(f.grant, named ? "calendar.personal.namedInstances" : "calendar.personal.instances",
    { ...source, eventId, ...dates });
  const occurrenceId = result.items[0]?.id;
  assert.ok(typeof occurrenceId === "string");
  f.calls.length = 0;
  return { ...f, args: { calendarId, eventId, occurrenceId }, instance, different };
}

for (const named of [false, true]) {
  const target = named ? other : calendar;
  const action = named ? "named.cancel" : "cancel";
  const issuer = named ? "calendar.personal.namedInstances" : "calendar.personal.instances";
  test(action + " binds only the selected instance to the series and its complete audience", async t => {
    const { queue, calls, plan, args, instance, different, grant } = await occurrenceFixture(t, named);
    const without = { ...grant, rights: grant.rights.filter(r => r.id !== issuer) };
    await assert.rejects(plan(action, args, without).review());
    await assert.rejects(plan(action, { ...args, eventId: different }).review());
    await assert.rejects(plan(action, { ...args, occurrenceId: args.eventId }).review());
    await assert.rejects(plan(action, { ...args, eventId: args.occurrenceId }).review());
    assert.equal(calls.length, 0);
    const effect = plan(action, args);
    queue(target, instance, target, instance, new Response(null, { status: 202 }));
    const preview = await effect.review();
    assert.equal(preview.fields.find(f => f.label === "Scope")?.value, "Only this occurrence in series Series=");
    assert.equal(preview.fields.find(f => f.label === "Event ID")?.value, instance.id);
    assert.equal(preview.fields.find(f => f.label === "Original start")?.value, instance.originalStart);
    assert.deepEqual(preview.fields.filter(f => f.label === "Notify").map(f => f.value), recipients);
    assert.deepEqual(await effect.review(), preview);
    assert.deepEqual(await effect.prepare(preview, "synthetic")(), { status: "Accepted" });
    const item = (named ? namedPath : base) + "/events/Event%3D";
    assert.equal(calls[1]?.url.split("?")[0], item);
    assert.equal(calls[3]?.url.split("?")[0], item);
    assert.equal(calls[4]?.url, item + "/cancel");
    assert.equal(calls[4]?.headers.get("If-Match"), instance["@odata.etag"]);
    assert.equal(calls.length, 5);
  });

  test(action + " rejects changed series, occurrence, recipient or grant on the final review", async t => {
    const { queue, calls, plan, args, instance, grant } = await occurrenceFixture(t, named);
    for (const override of [{ seriesMasterId: "Different=" }, { id: "Different=" }, { type: "seriesMaster" },
      { type: "singleInstance", seriesMasterId: null, originalStart: null }, { isOrganizer: false }]) {
      const effect = plan(action, args);
      queue(target, instance, target, { ...instance, ...override });
      const preview = await effect.review();
      await assert.rejects(effect.review(), { code: "unavailable" });
      assert.throws(() => effect.prepare(preview, "synthetic"));
    }
    for (const override of [{ originalStart: newDates.startDateTime }, { attendees: [instance.attendees[0]] },
      { changeKey: "new" }, { type: "exception" }]) {
      const effect = plan(action, args);
      queue(target, instance, target, { ...instance, ...override });
      const preview = await effect.review();
      await effect.review();
      assert.throws(() => effect.prepare(preview, "synthetic"));
    }
    const revoked = plan(action, args);
    queue(target, instance);
    const send = revoked.prepare(await revoked.review(), "synthetic");
    grant.rights = grant.rights.filter(r => r.id !== issuer);
    await assert.rejects(send());
    assert.ok(calls.every(request => request.method === "GET"));
  });
}

test("an instance lookup is optional for an individual event and never a creation input", async t => {
  const { plan, calls, queue, grant, eventId } = await existing(t);
  const without = { ...grant, rights: grant.rights.filter(r => r.id !== "calendar.personal.instances") };
  assert.throws(() => plan("appointment", { ...appointment, occurrenceId: eventId }), { code: "invalid_arguments" });
  queue(calendar, personal);
  await plan("deleteAppointment", { eventId }, without).review();
  assert.equal(calls.length, 2);
});

test("a selected exception keeps the original slot visible and sends an attendee response only to the organizer", async t => {
  const { plan, queue, calls, args } = await occurrenceFixture(t, true);
  const moved = { ...invitation, ...newTimes, type: "exception", seriesMasterId: "Series=", originalStart: dates.startDateTime };
  queue(other, moved, other, moved, new Response(null, { status: 202 }));
  const effect = plan("named.accept", args);
  const first = await effect.review();
  assert.deepEqual(await effect.review(), first);
  assert.equal(first.fields.find(f => f.label === "Scope")?.value, "Only this exception in series Series=");
  assert.equal(first.fields.find(f => f.label === "Your role")?.value, "Attendee");
  assert.equal(first.fields.find(f => f.label === "Original start")?.value, dates.startDateTime);
  assert.equal(first.fields.find(f => f.label === "Current time in UTC")?.value, newDates.startDateTime + " – " + newDates.endDateTime);
  assert.deepEqual(first.fields.filter(f => f.label === "Notify").map(f => f.value), ["host@example.org"]);
  assert.deepEqual(await effect.prepare(first, "synthetic")(), { status: "Accepted" });
  const request = calls.at(-1);
  assert.ok(request);
  assert.equal(request.url, namedPath + "/events/Event%3D/accept");
  assert.deepEqual(await request.json(), { sendResponse: true });
});

test("rescheduling an occurrence conditionally patches only the child and sends updates to its attendees", async t => {
  const { plan, queue, calls, args, instance } = await occurrenceFixture(t, false);
  queue(calendar, instance, { ...instance, ...newTimes, type: "exception" });
  const effect = plan("rescheduleMeeting", { ...args, ...newDates });
  const review = await effect.review();
  assert.deepEqual(review.fields.filter(f => f.label === "Notify").map(f => f.value), recipients);
  assert.deepEqual(await effect.prepare(review, "synthetic")(), { status: "Completed" });
  const request = calls.at(-1);
  assert.ok(request && request.method === "PATCH");
  assert.equal(request.url, exact);
  assert.equal(request.headers.get("If-Match"), instance["@odata.etag"]);
  assert.deepEqual(await request.json(), newTimes);
});

const enabled = { ...personal, isReminderOn: true };
const reminder = { eventId: personal.id, eventSubject: personal.subject, eventStartTime: times.start, eventEndTime: times.end,
  reminderFireTime: { dateTime: "2030-02-04T08:45:00.0000000", timeZone: "UTC" }, changeKey: "reminder-version" };
const reminders = { value: [reminder] };
const newReminderTime = "2030-02-04T08:55:00Z";

async function dueFixture(t: TestContext) {
  t.mock.timers.enable({ apis: ["Date"], now: Date.parse("2030-02-04T08:50:00Z") });
  const f = await fixture(t);
  f.queue(reminders);
  const { items } = await f.reader.read(f.grant, "calendar.personal.reminders", dates);
  const eventId = items[0]?.eventId;
  assert.ok(typeof eventId === "string" && eventId.startsWith("ref_"));
  f.calls.length = 0;
  return { ...f, eventId };
}

test("reminder approvals verify one event, due time and two independent versions without notifying attendees", async t => {
  const { queue, calls, plan, eventId } = await dueFixture(t);
  for (const action of ["dismissReminder", "snoozeReminder"]) {
    const snooze = action === "snoozeReminder";
    assert.deepEqual(change(action).right.requiresAny, [["calendar.personal.default"], ["calendar.personal.reminders"]]);
    assert.equal(change(action).right.effect, "write");
    const effect = plan(action, { eventId, ...(snooze && { newReminderTime }) });
    queue(calendar, enabled, reminders, calendar, enabled, reminders, new Response(null));
    const review = await effect.review();
    assert.deepEqual(await effect.review(), review);
    assert.equal(review.fields.find(field => field.label === "Reminder time in UTC")?.value, "2030-02-04T08:45:00.000Z");
    assert.equal(review.fields.find(field => field.label === "New reminder time in UTC")?.value, snooze ? newReminderTime : undefined);
    assert.equal(review.fields.find(field => field.label === "Notices")?.value, "None");
    assert.match(JSON.stringify(review.fields), /does not confirm whether a notification appeared/);
    assert.doesNotMatch(JSON.stringify(review.fields), /reminder-version|event-version|Garden/);
    assert.match(JSON.stringify(review.preconditions), /reminder-version/);
    assert.match(JSON.stringify(review.preconditions), /event-version/);
    assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/v1.0/me/reminderView(startDateTime='2030-02-04T08:59:00.0000000',endDateTime='2030-02-04T10:01:00.0000000')");
    assert.equal(new URL(calls.at(-2)?.url ?? "").searchParams.get("$select"),
      "id,subject,start,end,changeKey,isReminderOn,isDraft,isCancelled,isAllDay,type,seriesMasterId,recurrence");
    const dispatch = effect.prepare(review, "synthetic");
    assert.deepEqual(await dispatch(), { status: "Accepted" });
    const sent = calls.at(-1);
    assert.ok(sent);
    assert.equal(sent.url, exact + "/" + action);
    assert.equal(sent.method, "POST");
    assert.equal(sent.redirect, "manual");
    assert.equal(sent.headers.get("if-match"), personal["@odata.etag"]);
    if (snooze) assert.deepEqual(await sent.json(), { newReminderTime: { dateTime: newReminderTime.slice(0, -1), timeZone: "UTC" } });
    else assert.equal(sent.body, null);
    await assert.rejects(dispatch());
    assert.throws(() => effect.prepare(review, "synthetic"));
  }
  assert.equal(calls.length, 14);
});

test("only fresh single-instance reminders with exact event corroboration and a complete view qualify", async t => {
  const { plan, calls, queue, eventId, grant, calendarId } = await dueFixture(t);
  const denied = () => plan("dismissReminder", { eventId });
  assert.throws(() => plan("dismissReminder", { eventId, newReminderTime }));
  assert.throws(() => plan("snoozeReminder", { eventId, newReminderTime: "2030-02-04T08:55:00+00:00" }));
  assert.throws(() => plan("dismissReminder", { eventId }, { ...grant, rights: grant.rights.filter(r => r.id !== "calendar.dismissReminder") }));
  await assert.rejects(plan("dismissReminder", { eventId: calendarId }).review());
  await assert.rejects(plan("deleteAppointment", { eventId }).review());
  assert.equal(calls.length, 0);
  for (const overrides of [{ id: "Other" }, { type: "occurrence" }, { type: "exception" }, { type: "seriesMaster" },
    { seriesMasterId: "Master" }, { isReminderOn: false }, { isDraft: true }, { isCancelled: true },
    { recurrence: weekly }, { "@odata.etag": null }, { changeKey: "" }, { start: { ...times.start, timeZone: "GMT" } }]) {
    queue(calendar, { ...enabled, ...overrides });
    await assert.rejects(denied().review());
  }
  for (const page of [{ value: [] }, { value: [reminder, reminder] }, { ...reminders, "@odata.nextLink": "next" },
    { ...reminders, "@odata.deltaLink": "delta" }, { ...reminders, "@odata.count": 2 },
    ...[{ eventId: "Other" }, { eventSubject: "Other" }, { eventStartTime: times.end }, { eventEndTime: times.start },
      { changeKey: null }, { reminderFireTime: times.start }].map(delta => ({ value: [{ ...reminder, ...delta }] }))]) {
    queue(calendar, enabled, page);
    await assert.rejects(denied().review());
  }
  for (const proposed of ["2030-02-04T08:50:00Z", dates.startDateTime, dates.endDateTime]) {
    queue(calendar, enabled);
    await assert.rejects(plan("snoozeReminder", { eventId, newReminderTime: proposed }).review());
  }
  assert.ok(calls.every(call => call.method === "GET"));
});

test("reminder drift or a missed snooze deadline invalidates the exact approval before POST", async t => {
  const { queue, calls, plan, eventId } = await dueFixture(t);
  for (const [owner, event, view] of [[{ ...calendar, changeKey: "2" }, enabled, reminders],
    [calendar, { ...enabled, changeKey: "2" }, reminders], [calendar, { ...enabled, "@odata.etag": '"other"' }, reminders],
    [calendar, enabled, { value: [{ ...reminder, changeKey: "new" }] }],
    [calendar, enabled, { value: [{ ...reminder, reminderFireTime: { ...times.start, dateTime: "2030-02-04T08:48:00" } }] }]] as const) {
    const effect = plan("dismissReminder", { eventId });
    queue(calendar, enabled, reminders, owner, event, view);
    const before = await effect.review();
    await effect.review();
    assert.throws(() => effect.prepare(before, "synthetic"));
  }
  queue(calendar, enabled, reminders);
  const snooze = plan("snoozeReminder", { eventId, newReminderTime });
  const review = await snooze.review();
  const dispatch = snooze.prepare(review, "synthetic");
  t.mock.timers.tick(300000);
  await assert.rejects(dispatch());
  assert.ok(calls.every(call => call.method === "GET"));
});

test("only a correctly addressed empty 200 acknowledges a reminder change", async t => {
  const { queue, plan, eventId } = await dueFixture(t);
  for (const [reply, expected] of [[new Response(""), { status: "Accepted" }], [Response.json({}), { status: "Unknown" }],
    [new Response(null, { status: 202 }), { status: "Unknown" }], [new Response(null, { status: 412 }), { status: "Rejected", conflict: true }],
    [new Response(null, { headers: { "Content-Length": "8" } }), { status: "Unknown" }]] as const) {
    queue(calendar, enabled, reminders, reply);
    const effect = plan("dismissReminder", { eventId });
    assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), expected);
  }
});

test("dismiss and snooze cannot acknowledge each other’s empty 200 response", async t => {
  const { queue, calls, plan, eventId } = await dueFixture(t);
  for (const action of ["dismissReminder", "snoozeReminder"]) {
    const snooze = action === "snoozeReminder";
    const other = snooze ? "dismissReminder" : "snoozeReminder";
    queue(calendar, enabled, reminders, Object.defineProperty(new Response(null), "url", { value: exact + "/" + other }));
    const effect = plan(action, { eventId, ...(snooze && { newReminderTime }) });
    const dispatch = effect.prepare(await effect.review(), "synthetic");
    assert.deepEqual(await dispatch(), { status: "Unknown" });
    await assert.rejects(dispatch());
    assert.equal(calls.filter(r => r.method === "POST" && r.url === exact + "/" + action).length, 1);
  }
});
