import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { selfCalendarSpecs } from "../../src/calendar-self.ts";
import { defineRead } from "../../src/contracts.ts";
import { selfCalendarReads } from "../../src/reads/calendar-self.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const identity = { oid: "11111111-1111-4111-8111-111111111111", tid: "22222222-2222-4222-8222-222222222222" };
const range = { startDateTime: "2030-01-07T00:00:00Z", endDateTime: "2030-01-08T00:00:00Z" };
const calendar = { id: "Calendar=", name: "Team", color: "blue", canShare: true, isSharedWithMe: false, isDefaultCalendar: false };
const master = { id: "Event=", type: "seriesMaster", isAllDay: false, isCancelled: false, subject: "Review",
  start: { dateTime: "2030-01-07T10:00:00", timeZone: "UTC" }, end: { dateTime: "2030-01-07T11:00:00", timeZone: "UTC" },
  isOrganizer: false, showAs: "busy", responseStatus: { response: "accepted" }, isReminderOn: true, reminderMinutesBeforeStart: 5,
  recurrence: null, body: { content: "PRIVATE" }, attendees: ["PRIVATE"] };
const instance = { ...master, id: "Exception=", seriesMasterId: master.id, type: "exception", originalStart: range.startDateTime };

test("all signed-in calendar routes are direct reads with a closed authority and selector", () => {
  assert.equal(selfCalendarReads.length, 31);
  for (const spec of selfCalendarSpecs()) {
    const read = selfCalendarReads.find(r => r.transport.id === spec.op);
    assert.ok(read && evidenceReads.includes(read) && extraReads.includes(read));
    const { example, label, terms } = read.operation;
    const values: Record<string, string> = { ...range, calendarGroupId: "Group=", calendarId: calendar.id, eventId: master.id };
    const args = Object.fromEntries(Object.keys(example).map(name => [name, values[name]]));
    const { url } = read.plan(args, identity);
    assert.equal(url.origin, "https://graph.microsoft.com");
    const self = spec.target === "users";
    assert.equal(url.pathname, "/" + spec.version + spec.path.replace("{user-id}", identity.oid)
      .replace("{calendarGroup-id}", "Group%3D").replace("{calendar-id}", "Calendar%3D").replace("{event-id}", "Event%3D"));
    assert.equal(url.searchParams.has("$top"), spec.paging === "page");
    assert.equal(url.searchParams.has("startDateTime"), "calendarWindow" in spec);
    assert.doesNotMatch(String(url.searchParams.get("$select")), /body|attendees|contentBytes|webLink/);
    assert.equal(read.right.scopes[0], spec.op.endsWith(".attachments") ? "Calendars.Read" : "Calendars.ReadBasic");
    assert.throws(() => read.plan({ ...args, userId: identity.oid }, identity));
    if (self) assert.throws(() => read.plan(args));
    for (const change of [{ ownCalendar: !self }, { path: "/users/{user-id}/calendar/events" + "/extra" },
      { scope: "Calendars.Read.Shared" }, { fields: { subject: "string", body: "string" } }, { skipSelect: true }, { sharedResource: "calendar" }]) {
      assert.throws(() => defineRead(Object.assign({ ...spec, label, terms, example: args, description: "Test" }, change)));
    }
    if ("calendarWindow" in spec) assert.throws(() => read.plan({ ...args, endDateTime: "2030-02-08T00:00:00Z" }, identity));
  }
});

test("a protected series, calendar and group stay bound across detail, exceptions and attachment metadata", async t => {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, check) {
      check();
      const token = crypto.randomUUID();
      store.set(token, value);
      return token;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, selfCalendarReads);
  const grant: GraphGrant = { identity, clientId: "client", lineage: "line", generation: 1, revision: 1, rev: "rev", policyVersion: "one",
    rights: selfCalendarReads.map(c => c.right), recheck() {}, dispatch(_, prepare) { return prepare("synthetic")(); } };
  const calls: URL[] = [];
  const replies: unknown[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(new URL(request.url));
    assert.equal(request.method, "GET");
    assert.ok(replies.length);
    return Response.json(replies.shift());
  });
  const run = (op: string, args: Record<string, unknown>) => reader.read(grant, "calendar.self." + op, args);
  replies.push({ value: [{ id: "Group=", name: "A" }, { id: "Other=", name: "B" }] });
  const groups = await run("groups", {});
  const group = { calendarGroupId: groups.items[0]?.id };
  replies.push({ value: [calendar, { ...calendar, id: "Also=", name: "Also" },
    { ...calendar, isSharedWithMe: true, canShare: false }, { ...calendar, isDefaultCalendar: true }] });
  const calendars = await run("groupCalendars", group);
  assert.equal(calendars.items.length, 2);
  const parent = { ...group, calendarId: calendars.items[0]?.id };
  replies.push({ value: [master] });
  const events = await run("grouped.events", parent);
  const args = { ...parent, eventId: events.items[0]?.id };
  const count = calls.length;
  await assert.rejects(run("grouped.event", { ...args, calendarGroupId: groups.items[1]?.id }));
  await assert.rejects(run("grouped.event", { ...args, calendarId: calendars.items[1]?.id }));
  await assert.rejects(run("mailbox.event", { eventId: args.eventId }));
  await assert.rejects(run("grouped.event", { ...args, eventId: master.id }));
  assert.equal(calls.length, count);
  replies.push(master);
  const detail = await run("grouped.event", args);
  assert.equal(detail.items[0]?.id, args.eventId);
  assert.deepEqual(detail.items[0]?.responseStatus, { response: "accepted" });
  replies.push({ ...master, id: "Other=" });
  await assert.rejects(run("grouped.event", args));
  replies.push({ value: [instance, { ...instance, id: "Occurrence=", type: "occurrence" }] });
  const instances = await run("grouped.instances", { ...args, ...range });
  assert.deepEqual(instances.items.map(item => item.type), ["exception", "occurrence"]);
  assert.match(String(calls.at(-1)?.searchParams.get("$select")), /seriesMasterId/);
  for (const change of [{ id: master.id }, { type: "singleInstance" }, { seriesMasterId: "Other=" }, { seriesMasterId: null }]) {
    replies.push({ value: [{ ...instance, ...change }] });
    await assert.rejects(run("grouped.instances", { ...args, ...range }));
  }
  const file = { name: "agenda.txt", size: 30, contentType: "text/plain", isInline: false };
  replies.push({ value: [{ ...file, contentBytes: "PRIVATE" }] });
  const files = await run("grouped.attachments", args);
  assert.deepEqual(files.items, [file]);
  assert.doesNotMatch(JSON.stringify([groups, calendars, events, detail, instances, files]), /PRIVATE|Event=|Calendar=|Group=|Exception=|Other=|seriesMasterId/);
});
