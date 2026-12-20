import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { availabilityReads } from "../../src/reads/calendar-availability.ts";
import { availabilitySpecs } from "../../src/calendar-availability.ts";
import { defineRead } from "../../src/contracts.ts";
import { extraReads, evidenceReads } from "../../src/registry.ts";
import { reads, pendingCalendarReads } from "../../src/reads/calendar.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const interval = { startDateTime: "2030-02-04T09:00:00+01:00", endDateTime: "2030-02-04T11:00:00+01:00" };
const hidden = {
  body: { content: "PRIVATE" }, webLink: "PRIVATE", onlineMeeting: { joinUrl: "PRIVATE" },
  attendees: ["PRIVATE"], "@odata.id": "PRIVATE", seriesMasterId: "PRIVATE", owner: { address: "PRIVATE" },
};
const own = { id: "Own=", name: "Training", color: "lightBlue", canShare: true, isSharedWithMe: false, isDefaultCalendar: false };
const shared = { ...own, id: "Shared=", name: "Projects", sharingLevel: "full", calendarGroupId: "Group=",
  canShare: false, isSharedWithMe: true, canViewPrivateItems: false, canEdit: true };
const event = {
  id: "Series=", subject: "Practice", type: "seriesMaster", isAllDay: false, isCancelled: false,
  start: { dateTime: "2030-02-04T08:00:00", timeZone: "UTC" }, end: { dateTime: "2030-02-04T08:30:00", timeZone: "UTC" },
};
const recurrence = {
  pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday"], firstDayOfWeek: "sunday" },
  range: { type: "noEnd", startDate: "2030-02-04", endDate: null },
};
const detail = { ...event, showAs: "busy", responseStatus: { response: "accepted" }, isOrganizer: false,
  isReminderOn: true, reminderMinutesBeforeStart: 15, recurrence };
const exception = { ...event, id: "Exception=", type: "exception", originalStart: "2030-02-04T07:00:00Z" };
const summaryFields = "id,subject,start,end,type,isAllDay,isCancelled";
const detailFields = summaryFields + ",showAs,responseStatus,isOrganizer,isReminderOn,reminderMinutesBeforeStart,recurrence";
const checks = "isSharedWithMe,canShare,isDefaultCalendar";
const windowQuery = { ...interval, $select: summaryFields + ",originalStart", $top: "5" };
const ownQuery = { $select: "id,name,color," + checks, $top: "5" };
const attachment = { name: "Agenda.pdf", contentType: "application/pdf", size: 44, isInline: false };
const attachmentQuery = { $select: "name,contentType,size,isInline", $top: "5" };
const groupQuery = { $select: "id,name", $top: "5" };

function reference(page: Page) {
  const id = page.items[0]?.id;
  assert.ok(typeof id === "string" && id.startsWith("ref_"));
  return id;
}

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const evidence = [...reads, ...pendingCalendarReads, ...availabilityReads];
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, recheck) {
      recheck();
      const key = String(store.size).padStart(24, "0");
      store.set(key, value);
      return key;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, evidence);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "user" }, clientId: "client", lineage: "line", generation: 1,
    revision: 1, rev: "current", policyVersion: "policy", rights: evidence.map(r => r.right),
    recheck() {}, dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  let reply: unknown;
  const calls: Request[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return Response.json(reply);
  });
  async function get(op: string, args: object, path: string, query: Record<string, string>, ...values: object[]) {
    const rows = values.map(value => ({ ...hidden, ...value }));
    reply = query.$top ? { value: rows } : rows[0];
    const before = calls.length;
    const page = await reader.read(grant, "calendar." + op, args);
    assert.equal(calls.length, before + 1);
    const request = calls[before];
    assert.ok(request);
    assert.equal(request.method, "GET");
    assert.equal(request.redirect, "manual");
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path);
    assert.deepEqual(Object.fromEntries(url.searchParams), query);
    assert.doesNotMatch(JSON.stringify(page), /PRIVATE/);
    return page;
  }
  async function deny(op: string, args: object, code = "invalid_arguments", authorization = grant) {
    const count = calls.length;
    await assert.rejects(reader.read(authorization, "calendar." + op, args), { code });
    assert.equal(calls.length, count);
  }
  return { get, grant, reader, calls, deny, reply(value: unknown) { reply = value; } };
}

test("an explicitly shared calendar stays inside its listed group and separate from owned references", async t => {
  const { get, grant, reader, deny, reply } = fixture(t);
  const group = { id: "Group=", name: "Projects" };
  const calendarGroupId = reference(await get("groups.list", {}, "v1.0/me/calendarGroups", groupQuery, group));
  const selected = await get("groups.get", { calendarGroupId }, "v1.0/me/calendarGroups/Group%3D", { $select: "id,name" }, group);
  assert.deepEqual(selected.items, [{ id: calendarGroupId, name: group.name }]);
  const limited = { ...shared, id: "Limited=", name: "Times", sharingLevel: "availability", canEdit: false };
  const page = await get("shared.calendars", { calendarGroupId }, "beta/me/calendarGroups/Group%3D/calendars",
    { $select: "id,name,color,sharingLevel,canEdit,canViewPrivateItems,calendarGroupId," + checks, $top: "5" }, own, shared, limited);
  const calendarId = reference(page);
  assert.match(String(page.items[1]?.id), /^ref_/);
  assert.deepEqual(page.items, [
    { id: calendarId, name: shared.name, color: shared.color, sharingLevel: "full", canEdit: true, canViewPrivateItems: false },
    { id: page.items[1]?.id, name: limited.name, color: limited.color, sharingLevel: "availability", canEdit: false, canViewPrivateItems: false },
  ]);
  await deny("personal.namedEvents", { calendarId });
  await deny("groups.events", { calendarGroupId, calendarId });
  await deny("shared.calendars", { calendarGroupId: group.id });
  await deny("shared.calendars", { calendarGroupId }, "unavailable", {
    ...grant, rights: grant.rights.filter(right => !right.scopes.includes("Calendars.Read.Shared")),
  });
  for (const change of [{ calendarGroupId: "Other" }, { canViewPrivateItems: null }, { canEdit: "true" }]) {
    reply({ value: [{ ...shared, ...change }] });
    await assert.rejects(reader.read(grant, "calendar.shared.calendars", { calendarGroupId }), { code: "provider_error" });
  }
});

test("default calendar references bind event details and expanded occurrences to their source", async t => {
  const { get, deny, reader, grant, reply } = fixture(t);
  const root = "v1.0/me/calendar";
  const calendar = await get("personal.default", {}, root, { $select: "id,name,color" }, { ...own, isDefaultCalendar: true });
  assert.deepEqual(calendar.items, [{ id: reference(calendar), name: own.name, color: own.color }]);
  const eventId = reference(await get("personal.events", {}, root + "/events", { $select: summaryFields, $top: "5" }, event));
  const path = root + "/events/Series%3D";
  const files = await get("personal.attachments", { eventId }, path + "/attachments", attachmentQuery,
    { ...attachment, contentBytes: "PRIVATE", contentId: "PRIVATE" },
    { ...attachment, name: "https://PRIVATE.invalid", contentType: "text/html; PRIVATE" });
  assert.deepEqual(files.items, [attachment, { ...attachment, name: "Attachment name hidden", contentType: null }]);
  const details = await get("personal.event", { eventId }, path, { $select: detailFields }, {
    ...detail, responseStatus: { ...detail.responseStatus, time: "PRIVATE" },
    recurrence: { ...recurrence, pattern: { ...recurrence.pattern, token: "PRIVATE" } },
  });
  assert.deepEqual(details.items, [{ ...detail, id: eventId }]);
  const instances = await get("personal.instances", { eventId, ...interval }, path + "/instances", windowQuery, exception);
  assert.deepEqual(instances.items, [{ ...exception, id: reference(instances) }]);
  const view = await get("personal.view", interval, root + "/calendarView", windowQuery, exception);
  const occurrenceId = reference(view);
  await get("personal.event", { eventId: occurrenceId }, root + "/events/Exception%3D",
    { $select: detailFields }, { ...detail, ...exception, recurrence: null });
  await deny("personal.event", { eventId: event.id });
  await deny("personal.instances", { eventId: reference(instances), ...interval });
  await deny("personal.view", { ...interval, endDateTime: interval.startDateTime });
  await deny("personal.view", { ...interval, startDateTime: "2030-01-01T08:00:00Z" });
  await deny("personal.instances", { eventId, endDateTime: interval.endDateTime });
  reply({ ...detail, id: "Wrong" });
  await assert.rejects(reader.read(grant, "calendar.personal.event", { eventId }), { code: "provider_error" });
});

test("owned event references reject hidden, default, switched and revoked authority paths", async t => {
  const { get, deny, grant, reader, reply } = fixture(t);
  const root = "v1.0/me/calendars";
  const list = await get("personal.calendars", {}, root, ownQuery, own, shared,
    { ...own, isDefaultCalendar: true }, { ...own, canShare: false });
  const calendarId = reference(list);
  assert.deepEqual(list.items, [{ id: calendarId, name: own.name, color: own.color }]);
  const other = reference(await get("personal.calendars", {}, root, ownQuery, { ...own, id: "Other" }));
  const path = root + "/Own%3D";
  await get("personal.calendar", { calendarId }, path, { $select: "id,name,color," + checks }, own);
  reply({ ...own, canShare: false });
  await assert.rejects(reader.read(grant, "calendar.personal.calendar", { calendarId }), { code: "unavailable" });
  const eventId = reference(await get("personal.namedEvents", { calendarId }, path + "/events",
    { $select: summaryFields, $top: "5" }, event));
  const args = { calendarId, eventId };
  const single = path + "/events/Series%3D";
  const files = await get("personal.namedAttachments", args, single + "/attachments", attachmentQuery,
    { ...attachment, item: { body: "PRIVATE" } });
  assert.deepEqual(files.items, [attachment]);
  await deny("personal.namedAttachments", { ...args, calendarId: other });
  await deny("personal.attachments", { eventId });
  const result = await get("personal.namedEvent", args, single, { $select: detailFields }, detail);
  assert.deepEqual(result.items, [{ ...detail, id: eventId }]);
  await get("personal.namedInstances", { ...args, ...interval }, single + "/instances", windowQuery, exception);
  const view = await get("personal.namedView", { calendarId, ...interval }, path + "/calendarView", windowQuery, exception);
  await deny("personal.namedEvent", { eventId: reference(view), calendarId: other });
  await deny("personal.namedInstances", { ...args, ...interval, calendarId: other });
  await deny("personal.namedEvent", { ...args, eventId: event.id });
  await deny("personal.event", { eventId });
  await deny("personal.namedEvent", args, "invalid_arguments", { ...grant, revision: 2 });
  await deny("personal.namedEvent", args, "unavailable", {
    ...grant, rights: grant.rights.filter(right => right.id !== "calendar.personal.calendars"),
  });
  reply({ value: [{ ...own, canShare: null }] });
  await assert.rejects(reader.read(grant, "calendar.personal.calendars", {}), { code: "provider_error" });
});

test("availability sends one bounded UTC query and returns only matching slot strings", async t => {
  const { reader, grant, reply, calls, deny } = fixture(t);
  const op = "calendar.availability.schedule";
  const schedules = ["Room@example.org", "user@example.org"];
  const args = { ...interval, schedules };
  const room = { scheduleId: "room@example.org", availabilityView: "0132", scheduleItems: ["PRIVATE"] };
  const user = { scheduleId: "user@example.org", availabilityView: "0002", workingHours: "PRIVATE" };
  reply({ value: [user, room] });
  const result = await reader.read(grant, op, args);
  const request = calls[0];
  assert.ok(request);
  assert.equal(request.method, "POST");
  assert.equal(request.url, "https://graph.microsoft.com/v1.0/me/calendar/getSchedule");
  assert.deepEqual(await request.json(), { schedules, availabilityViewInterval: 30,
    startTime: { dateTime: "2030-02-04T08:00:00.000", timeZone: "UTC" },
    endTime: { dateTime: "2030-02-04T10:00:00.000", timeZone: "UTC" },
  });
  assert.deepEqual(result.items, [
    { scheduleId: schedules[0], availabilityView: "0132" }, { scheduleId: schedules[1], availabilityView: "0002" },
  ]);
  for (const invalid of [{ ...args, limit: 2 }, { ...args, schedules: ["any"] }, { ...args, schedules: [] },
    { ...args, schedules: ["room@example.org", "Room@example.org"] }, { ...args, endDateTime: "2030-02-04T10:05:00Z" }])
    await deny("availability.schedule", invalid);
  for (const value of [[user], [user, user], [room, { ...user, availabilityView: "0" }], [room, { ...user, error: {} }]]) {
    reply({ value });
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
  }
});

test("work recurrence keeps time zone and omits location identifiers", async t => {
  const { get } = fixture(t);
  const row = { start: event.start, end: event.end, recurrence, workLocationType: "office" };
  const page = await get("work.recurrences", {}, "v1.0/me/settings/workHoursAndLocations/recurrences",
    { $select: "start,end,recurrence,workLocationType", $top: "5" }, { ...row, id: "PRIVATE", placeId: "PRIVATE" });
  assert.deepEqual(page.items, [row]);
});

test("every calendar read denies unselected rights and extra selectors before dispatch", async t => {
  const { reader, grant, calls } = fixture(t);
  for (const { operation, right } of reads) {
    const without = { ...grant, rights: grant.rights.filter(granted => granted.id !== right.id) };
    await assert.rejects(reader.read(without, operation.op, operation.example), { code: "unavailable" });
    await assert.rejects(reader.read(grant, operation.op, { ...operation.example, userId: "another" }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
});

test("a calendar group, owned calendar and event form one protected chain", async t => {
  const { get, deny, grant } = fixture(t);
  const root = "v1.0/me/calendarGroups";
  const calendarGroupId = reference(await get("groups.list", {}, root, groupQuery, { id: "Group=", name: "My group" }));
  const otherGroup = reference(await get("groups.list", {}, root, groupQuery, { id: "Other=", name: "Other group" }));
  const collection = root + "/Group%3D/calendars";
  const listed = await get("groups.calendars", { calendarGroupId }, collection, ownQuery,
    own, shared, { ...own, isDefaultCalendar: true }, { ...own, canShare: false });
  const calendarId = reference(listed);
  assert.deepEqual(listed.items, [{ id: calendarId, name: own.name, color: own.color }]);
  const parent = { calendarGroupId, calendarId };
  const path = collection + "/Own%3D";
  await get("groups.calendar", parent, path, { $select: "id,name,color," + checks }, own);
  const eventId = reference(await get("groups.events", parent, path + "/events", { $select: summaryFields, $top: "5" }, event));
  const args = { ...parent, eventId };
  const single = path + "/events/Series%3D";
  const result = await get("groups.event", args, single, { $select: detailFields }, detail);
  assert.deepEqual(result.items, [{ ...detail, id: eventId }]);
  const files = await get("groups.attachments", args, single + "/attachments", attachmentQuery,
    { ...attachment, sourceUrl: "PRIVATE", id: "PRIVATE" });
  assert.deepEqual(files.items, [attachment]);
  const other = reference(await get("groups.calendars", { calendarGroupId }, collection, ownQuery, { ...own, id: "Other" }));
  const instances = await get("groups.instances", { ...args, ...interval }, single + "/instances", windowQuery, exception);
  assert.deepEqual(instances.items, [{ ...exception, id: reference(instances) }]);
  const view = await get("groups.view", { ...parent, ...interval }, path + "/calendarView", windowQuery, exception);
  const fromView = { ...parent, eventId: reference(view) };
  await get("groups.event", fromView, path + "/events/Exception%3D", { $select: detailFields },
    { ...detail, ...exception, recurrence: null });
  await deny("groups.view", { ...parent, ...interval, calendarGroupId: otherGroup });
  await deny("groups.view", { ...parent, ...interval, endDateTime: interval.startDateTime });
  await deny("groups.instances", { ...args, ...interval, calendarId: other });
  await deny("groups.event", { ...args, eventId: reference(instances) });
  await deny("groups.attachments", { ...args, calendarId: other });
  await deny("groups.event", { ...args, calendarGroupId: otherGroup });
  await deny("groups.events", { ...parent, calendarGroupId: otherGroup });
  await deny("personal.namedEvents", { calendarId });
  await deny("groups.event", args, "unavailable", { ...grant, rights: grant.rights.filter(r => r.id !== "calendar.groups.list") });
});

test("work location visibility omits plans and exact locations", async t => {
  const { get } = fixture(t);
  const value = { maxSharedWorkLocationDetails: "approximate" };
  const page = await get("work.visibility", {}, "v1.0/me/settings/workHoursAndLocations",
    { $select: "maxSharedWorkLocationDetails" }, { ...value, occurrences: "PRIVATE", placeId: "PRIVATE" });
  assert.deepEqual(page.items, [value]);
});

test("organization places use documented literal casts with independent rights and no room list expansion", async t => {
  const { get, deny } = fixture(t);
  const place = { displayName: "North", emailAddress: "north@example.org" };
  const room = { ...place, capacity: 12, isWheelChairAccessible: null };
  for (const [name, cast] of [["rooms", "room"], ["roomLists", "roomlist"], ["workspaces", "workspace"]] as const) {
    const fields = name === "roomLists" ? place : room;
    const result = await get("places." + name, {}, "v1.0/places/microsoft.graph." + cast,
      { $select: Object.keys(fields).join(","), $top: "5" },
      { ...room, id: "PRIVATE", rooms: ["PRIVATE"], geoCoordinates: "PRIVATE", phone: "PRIVATE" });
    assert.deepEqual(result.items, [fields]);
    await deny("places." + name, { type: "desk" });
  }
});

test("a bounded UTC work plan view uses only the pinned function arguments and omits location IDs", async t => {
  const { get, deny } = fixture(t);
  const dates = { startDateTime: "2030-02-04T00:00:00Z", endDateTime: "2030-02-05T00:00:00Z" };
  const row = { start: event.start, end: event.end, workLocationType: "office" };
  const path = "v1.0/me/settings/workHoursAndLocations/occurrencesView(startDateTime='2030-02-04T00:00:00Z',endDateTime='2030-02-05T00:00:00Z')";
  const page = await get("work.occurrences", dates, path, { $select: "start,end,workLocationType", $top: "5" },
    { ...row, id: "PRIVATE", recurrenceId: "PRIVATE", placeId: "PRIVATE", place: { address: "PRIVATE" } });
  assert.deepEqual(page.items, [row]);
  await deny("work.occurrences", interval);
  await deny("work.occurrences", { ...dates, endDateTime: "2030-03-08T00:00:00Z" });
  await deny("work.occurrences", { ...dates, endDateTime: dates.startDateTime });
});

test("reminders use the documented quoted UTC interval and seal only reminder event references", async t => {
  const { reader, grant, reply, calls, deny } = fixture(t);
  const args = { startDateTime: "2030-02-04T00:00:00.345Z", endDateTime: "2030-02-05T00:00:00Z" };
  const item = { eventId: event.id, eventSubject: event.subject, eventStartTime: event.start, eventEndTime: event.end,
    reminderFireTime: { dateTime: "2030-02-04T07:45:00.0000000", timeZone: "UTC" } };
  reply({ value: [{ ...item, changeKey: "PRIVATE", eventLocation: "PRIVATE", eventWebLink: "PRIVATE" }] });
  const read = () => reader.read(grant, "calendar.personal.reminders", args);
  const page = await read();
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/me/reminderView(startDateTime='2030-02-04T00:00:00.3450000',endDateTime='2030-02-05T00:00:00.0000000')");
  const eventId = page.items[0]?.eventId;
  assert.ok(typeof eventId === "string" && eventId.startsWith("ref_"));
  assert.deepEqual(page.items, [{ ...item, eventId }]);
  assert.doesNotMatch(JSON.stringify(page), /PRIVATE|Series=/);
  await deny("personal.event", { eventId });
  for (const invalid of [interval, { ...args, limit: 2 }, { ...args, endDateTime: args.startDateTime },
    { ...args, endDateTime: "2030-03-10T00:00:00Z" }, { ...args, startDateTime: "2030-02-04T00:00:00Z')" }]) {
    await deny("personal.reminders", invalid);
  }
  reply({ value: [{ ...item, eventId: undefined }] });
  await assert.rejects(read());
  reply({ value: Array(11).fill(item) });
  await assert.rejects(read());
});

const account = { oid: "11111111-1111-4111-8111-111111111111", tid: "22222222-2222-4222-8222-222222222222" };
const addresses = ["Alex@example.org", "Robin@example.org"];
const meeting = { ...interval, attendees: addresses };
const free = (address: string) => ({ availability: "free", attendee: { emailAddress: { address } } });
const suggestion = {
  confidence: 100, organizerAvailability: "free", locations: ["PRIVATE"], suggestionReason: "PRIVATE",
  meetingTimeSlot: { start: { ...event.start, dateTime: event.start.dateTime + ".0000000" }, end: event.end },
  attendeeAvailability: [free("robin@example.org"), free("alex@example.org")],
};

test("meeting suggestions return only exact, independently free UTC slots", async t => {
  const { grant, reader, calls, reply } = fixture(t);
  const signed = { ...grant, identity: account };
  for (const own of [false, true]) {
    const op = own ? "calendar.availability.selfSuggestions" : "calendar.availability.suggestions";
    const valid = { ...hidden, meetingTimeSuggestions: [suggestion] };
    reply(valid);
    const page = await reader.read(signed, op, meeting);
    assert.deepEqual(page.items, [{ meetingTimeSuggestions: [{ start: "2030-02-04T08:00:00.000Z", end: "2030-02-04T08:30:00.000Z" }] }]);
    assert.equal(page.complete, true);
    const request = calls.at(-1)!;
    assert.equal(request.method, "POST");
    assert.equal(request.url, "https://graph.microsoft.com/v1.0/" + (own ? "users/" + account.oid : "me") + "/findMeetingTimes");
    assert.deepEqual(await request.json(), {
      attendees: addresses.map(address => ({ type: "required", emailAddress: { address } })),
      timeConstraint: { activityDomain: "work", timeSlots: [{
        start: { dateTime: "2030-02-04T08:00:00.000", timeZone: "UTC" },
        end: { dateTime: "2030-02-04T10:00:00.000", timeZone: "UTC" },
      }] }, maxCandidates: 5, meetingDuration: "PT30M", minimumAttendeePercentage: 100,
      isOrganizerOptional: false, returnSuggestionReasons: false,
    });
    const before = calls.length;
    if (own) await assert.rejects(reader.read(grant, op, meeting));
    for (const patch of [{ attendees: [] }, { attendees: Array(6).fill(addresses[0]) },
      { attendees: ["User@example.org", "user@example.org"] }, { attendees: ["bad"] }, { userId: account.oid },
      { endDateTime: "2030-02-04T09:05:00+01:00" }, { endDateTime: "2030-03-18T09:00:00Z" },
      { meetingDuration: "PT90M" }, { subject: "Send an invitation" }]) {
      await assert.rejects(reader.read(signed, op, { ...meeting, ...patch }));
    }
    assert.equal(calls.length, before);
    for (const change of [{ organizerAvailability: "tentative" }, { confidence: 99 },
      { attendeeAvailability: [free("alex@example.org"), { ...free("robin@example.org"), availability: "busy" }] }]) {
      reply({ meetingTimeSuggestions: [{ ...suggestion, ...change }] });
      assert.deepEqual((await reader.read(signed, op, meeting)).items, [{ meetingTimeSuggestions: [] }]);
    }
    for (const change of [{ attendeeAvailability: [] }, { attendeeAvailability: [free("alex@example.org"), free("other@example.org")] },
      { attendeeAvailability: [free("alex@example.org"), free("Alex@example.org")] },
      { meetingTimeSlot: { start: event.start, end: event.start } },
      { meetingTimeSlot: { start: { ...event.start, timeZone: "Pacific Standard Time" }, end: event.end } },
      { meetingTimeSlot: { start: { ...event.start, dateTime: "2030-02-05T08:00:00" }, end: { ...event.end, dateTime: "2030-02-05T08:30:00" } } }]) {
      reply({ meetingTimeSuggestions: [{ ...suggestion, ...change }] });
      await assert.rejects(reader.read(signed, op, meeting), { code: "provider_error" });
    }
    for (const data of [{}, { meetingTimeSuggestions: [suggestion, suggestion] }, { meetingTimeSuggestions: Array(6).fill(suggestion) },
      { ...valid, "@odata.nextLink": request.url }]) {
      reply(data);
      await assert.rejects(reader.read(signed, op, meeting));
    }
  }
});

test("signed-in schedule binds the account and can never return event details", async t => {
  const { grant, reader, calls, reply } = fixture(t);
  const signed = { ...grant, identity: account };
  const args = { schedules: addresses, ...interval };
  const op = "calendar.availability.selfSchedule";
  reply({ value: addresses.map(scheduleId => ({ scheduleId, availabilityView: "0132", scheduleItems: ["PRIVATE"] })) });
  await assert.rejects(reader.read(grant, op, args));
  await assert.rejects(reader.read(signed, op, { ...args, userId: account.oid }));
  assert.equal(calls.length, 0);
  assert.deepEqual((await reader.read(signed, op, args)).items, addresses.map(scheduleId => ({ scheduleId, availabilityView: "0132" })));
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/users/" + account.oid + "/calendar/getSchedule");
  assert.equal(calls[0]?.method, "POST");
  assert.deepEqual(await calls[0]?.json(), { schedules: addresses, availabilityViewInterval: 30,
    startTime: { dateTime: "2030-02-04T08:00:00.000", timeZone: "UTC" },
    endTime: { dateTime: "2030-02-04T10:00:00.000", timeZone: "UTC" } });
});

test("availability takes one to five supplied addresses across domains, without a directory lookup", async t => {
  const { grant, reader, calls, reply } = fixture(t);
  const signed = { ...grant, identity: account };
  const supplied = ["alex@example.org", "guest@outside.example", "room@venue.example", "a@example.org", "x@example.org"];
  for (const name of ["schedule", "selfSchedule", "suggestions", "selfSuggestions"]) {
    const op = "calendar.availability." + name;
    const suggestions = /suggestions/i.test(name);
    const args = (values: string[]) => ({ ...interval, [suggestions ? "attendees" : "schedules"]: values });
    const count = calls.length;
    await assert.rejects(reader.read(signed, op, args([...supplied, "sixth@example.org"])), { code: "invalid_arguments" });
    assert.equal(calls.length, count);
    reply(suggestions ? { meetingTimeSuggestions: [] } :
      { value: supplied.map(scheduleId => ({ scheduleId, availabilityView: "0001" })) });
    await reader.read(signed, op, args(supplied));
    assert.equal(calls.length, count + 1);
    const request = calls.at(-1)!;
    const actor = name.startsWith("self") ? "users/" + account.oid : "me";
    assert.equal(request.url, "https://graph.microsoft.com/v1.0/" + actor + (suggestions ? "/findMeetingTimes" : "/calendar/getSchedule"));
    const serialized = await request.text();
    for (const address of supplied) assert.ok(serialized.includes(JSON.stringify(address)));
  }
});

test("the availability query compiler rejects a replaced path, grant, body, policy or projection", () => {
  for (const spec of availabilitySpecs()) {
    const read = availabilityReads.find(r => r.transport.id === spec.op);
    assert.ok(read && evidenceReads.includes(read) && extraReads.includes(read));
    const { label, terms, example } = read.operation;
    for (const patch of [{ path: "/me/events" }, { scope: "Calendars.ReadWrite.Shared" }, { version: "beta" }, { body: {} },
      { fields: { attendees: "string" } }, { ownAvailability: false }, { meetingTimes: false }]) {
      assert.throws(() => defineRead(Object.assign({ ...spec, label, terms, example, description: "Test" }, patch)));
    }
  }
});
