import assert from "node:assert/strict";
import test from "node:test";
import type { ChangeTransport } from "./resolution.ts";
import { actionProof } from "./resolution-actions.ts";

function creation(invite: boolean): ChangeTransport {
  const calendarAction = invite ? "invite" : "appointment";
  const id = "calendar." + calendarAction;
  const operationId = "me.calendar.CreateEvents";
  const preflights = [{
    version: "v1.0", path: "/me/calendar", method: "GET", operationId: "me.GetCalendar", consumer: operationId,
    scope: "Calendars.ReadBasic", documentation: "calendar-get", role: "preflight", paging: "single",
    effect: "read", id: id + ".preflight", authority: id, target: "me", projection: "{}",
    preconditions: JSON.stringify({ match: "calendarId", owner: true, isDefaultCalendar: true, canEdit: true }),
  }] as const;
  return {
    version: "v1.0", path: "/me/calendar/events", method: "POST", operationId,
    scope: "Calendars.ReadWrite", documentation: "user-post-events", role: "change", paging: "single",
    effect: invite ? "send" : "write", id, authority: id, target: "me", preflights,
    projection: JSON.stringify(["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]),
    preconditions: JSON.stringify({ preflights, guard: "calendar", calendarAction, status: 201, role: "owner",
      timeZone: "UTC", pattern: "weekly", attendeeType: invite ? "required" : null,
      consumes: { calendarId: { kind: "calendar.default", from: ["calendar.personal.default"] } },
      fields: ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])] }),
  };
}

function named(t: ChangeTransport): ChangeTransport {
  const p = JSON.parse(t.preconditions);
  const id = t.id.replace("calendar.", "calendar.named.");
  const operationId = t.operationId.replace("me.calendar.events.", "me.calendars.calendar.events.")
    .replace(/^me\.calendar\./, "me.calendars.");
  const path = (url: string) => url.replace("/me/calendar", "/me/calendars/{calendar-id}");
  const preflights = t.preflights.map((step, i) => ({ ...step, path: path(step.path),
    operationId: i ? "me.calendars.GetEvents" : "me.GetCalendars", consumer: operationId, authority: id,
    preconditions: i ? step.preconditions : JSON.stringify({ ...JSON.parse(step.preconditions), isDefaultCalendar: false }) }));
  return { ...t, id, authority: id, operationId, path: path(t.path), preflights,
    preconditions: JSON.stringify({ ...p, named: true, preflights, consumes: {
      calendarId: { kind: "calendar.owned", from: ["calendar.personal.calendars"] },
      ...(p.consumes.eventId && { eventId: { kind: "calendar.namedEvent",
        from: ["calendar.personal.namedEvents", "calendar.personal.namedView"], parents: ["calendarId"] } }),
    } }) };
}

test("calendar create rights distinguish appointments from meeting invitations", () => {
  const own = creation(false);
  const send = creation(true);
  assert.equal(actionProof(own)?.sourceId, "v1.0:me.calendar.CreateEvents");
  assert.deepEqual(actionProof(send), actionProof(own));
  for (const action of [own, send]) {
    const other = named(action);
    assert.equal(actionProof(other)?.sourceId, "v1.0:me.calendars.CreateEvents");
    assert.throws(() => actionProof({ ...other, path: action.path }));
    assert.throws(() => actionProof({ ...other, preflights: action.preflights }));
    assert.throws(() => actionProof({ ...other, preconditions: action.preconditions }));
  }
  assert.throws(() => actionProof({ ...send, effect: "write" }));
  assert.throws(() => actionProof({ ...own, scope: "Calendars.ReadWrite.Shared" }));
  assert.throws(() => actionProof({ ...own, preflights: [] }));
  const p = JSON.parse(own.preconditions);
  for (const change of [{ fields: [...p.fields, "attendees"] }, { attendeeType: "required" }, { role: "attendee" },
    { consumes: { calendarId: { kind: "calendar.default", from: ["calendar.shared.calendars"] } } }]) {
    assert.throws(() => actionProof({ ...own, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
});

test("event actions bind the exact actor, guarded event and notification decision", () => {
  for (const [name, verb, slug, effect, status] of [
    ["rescheduleAppointment", "PATCH", "update", "write", 200],
    ["rescheduleMeeting", "PATCH", "update", "send", 200],
    ["deleteAppointment", "DELETE", "delete", "write", 204],
    ["accept", "POST", "accept", "send", 202],
    ["decline", "POST", "decline", "send", 202],
    ["tentativelyAccept", "POST", "tentativelyaccept", "send", 202],
    ["cancel", "POST", "cancel", "send", 202],
  ] as const) {
    const base = creation(false);
    const [first] = base.preflights;
    assert(first);
    const event = { ...first, path: "/me/calendar/events/{event-id}",
      preconditions: JSON.stringify({ match: "eventId", etag: true, recipientLimit: 5, seriesMaster: false }) };
    const response = verb === "POST" && name !== "cancel";
    const id = "calendar." + name;
    const binding = { guard: "calendar", calendarAction: name, role: response ? "attendee" : "organizer",
      sendResponse: response ? true : undefined, status, ifMatch: true, timeZone: "UTC",
      fields: verb === "PATCH" ? ["startDateTime", "endDateTime"] : [],
      consumes: { calendarId: { kind: "calendar.default", from: ["calendar.personal.default"] },
        eventId: { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] } } };
    const operationId = verb === "PATCH" ? "me.calendar.UpdateEvents" : verb === "DELETE"
      ? "me.calendar.DeleteEvents" : "me.calendar.events.event." + name;
    const t = { ...base, operationId, id, authority: id, effect, preflights: [first, event], method: verb,
      path: event.path + (verb === "POST" ? "/" + name : ""), documentation: "event-" + slug,
      preconditions: JSON.stringify(binding),
      projection: JSON.stringify(verb === "PATCH" ? ["id", "start", "end", "attendees", "type", "isOrganizer", "isCancelled"] : []) };
    assert.equal(actionProof(t)?.checks[1]?.sourceId, "v1.0:me.calendar.GetEvents");
    const other = named(t);
    assert.equal(actionProof(other)?.checks[1]?.sourceId, "v1.0:me.calendars.GetEvents");
    assert.throws(() => actionProof({ ...other, operationId }));
    for (const [change, occurrenceId] of [
      [t, { kind: "calendar.defaultInstance", from: ["calendar.personal.instances"], parents: ["eventId"] }],
      [other, { kind: "calendar.namedInstance", from: ["calendar.personal.namedInstances"], parents: ["calendarId", "eventId"] }],
    ] as const) {
      const state = { ...JSON.parse(change.preconditions), seriesMatch: true, occurrence: { occurrenceId } };
      const series = { ...change, preconditions: JSON.stringify(state), preflights: change.preflights.map((item, index) =>
        index ? { ...item, preconditions: JSON.stringify({ ...JSON.parse(item.preconditions), occurrenceMatch: "seriesMasterId" }) } : item) };
      assert.deepEqual(actionProof(series), actionProof(change));
      assert.throws(() => actionProof({ ...series, preflights: change.preflights }));
      assert.throws(() => actionProof({ ...series, preconditions: JSON.stringify({ ...state,
        occurrence: { occurrenceId: { ...occurrenceId, parents: [] } } }) }));
    }
    const unbound = JSON.parse(other.preconditions);
    delete unbound.consumes.eventId.parents;
    assert.throws(() => actionProof({ ...other, preconditions: JSON.stringify(unbound) }));
    assert.throws(() => actionProof({ ...t, preflights: [first] }));
    for (const change of [{ ifMatch: false }, { role: "owner" }, { sendResponse: false }, { fields: ["attendees"] }]) {
      assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...binding, ...change }) }));
    }
  }
});

test("a reminder action requires its own event reference and a complete fresh reminder view", () => {
  const base = creation(false);
  const [first] = base.preflights;
  assert(first);
  for (const calendarAction of ["dismissReminder", "snoozeReminder"]) {
    const id = "calendar." + calendarAction;
    const event: typeof first = { ...first, path: "/me/calendar/events/{event-id}", operationId: "me.calendar.GetEvents",
      scope: "Calendars.Read", documentation: "event-get",
      projection: JSON.stringify(["id", "subject", "start", "end", "changeKey", "isReminderOn",
        "isDraft", "isCancelled", "isAllDay", "type", "seriesMasterId", "recurrence"]),
      preconditions: JSON.stringify({ match: "eventId", etag: true, singleInstance: true, isReminderOn: true }) };
    const view: typeof first = { ...first, operationId: "v1.0:api/user-reminderview.md#GET /me/reminderView(startDateTime='{}',endDateTime='{}')",
      path: "/me/reminderView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')", paging: "page" as const,
      projection: JSON.stringify(["eventId", "eventSubject", "eventStartTime", "eventEndTime", "reminderFireTime", "changeKey"]),
      documentation: "user-reminderview", preconditions: JSON.stringify({
        match: "eventId", unique: true, changeKey: true, triggered: true, timeZone: "UTC", complete: true,
      }) };
    const binding = { guard: "calendar", role: "owner", timeZone: "UTC", ifMatch: true, calendarAction, status: 200,
      fields: calendarAction === "snoozeReminder" ? ["newReminderTime"] : [],
      consumes: { calendarId: { kind: "calendar.default", from: ["calendar.personal.default"] },
        eventId: { kind: "calendar.reminderEvent", from: ["calendar.personal.reminders"] } } };
    const t: ChangeTransport = { ...base, id, authority: id, operationId: "me.calendar.events.event." + calendarAction,
      documentation: "event-" + calendarAction.toLowerCase(), path: event.path + "/" + calendarAction,
      preflights: [first, event, view], preconditions: JSON.stringify(binding), projection: "[]" };
    assert.equal(actionProof(t)?.checks[2]?.sourceId, view.operationId);
    for (const invalid of [{ fields: ["attendees"] }, { consumes: {} }, { status: 202 }, { role: "attendee" },
      { sendResponse: true }, { seriesMatch: true }, { ifMatch: false }]) {
      assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...binding, ...invalid }) }));
    }
    for (const invalid of [{ projection: "[]" }, { version: "beta" as const }, { path: view.path.replace("startDateTime", "StartDateTime") },
      { preconditions: JSON.stringify({ ...JSON.parse(view.preconditions), complete: false }) }]) {
      assert.throws(() => actionProof({ ...t, preflights: [first, event, { ...view, ...invalid }] }));
    }
    assert.throws(() => actionProof({ ...t, preflights: [first, event] }));
    assert.throws(() => actionProof({ ...t, preflights: [first, { ...event, preconditions: "{}" }, view] }));
  }
});
