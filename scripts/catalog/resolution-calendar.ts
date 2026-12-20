import assert from "node:assert/strict";
import type { Action } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const update = "v1.0:me.calendar.UpdateEvents";
const create = "v1.0:me.calendar.CreateEvents";
export const calendarPairs = new Map([
  ["v1.0:me.calendars.CreateEvents", ["calendar.named.appointment", "calendar.named.invite"]],
  ["v1.0:me.calendars.UpdateEvents", ["calendar.named.rescheduleAppointment", "calendar.named.rescheduleMeeting"]],
  [create, ["calendar.appointment", "calendar.invite"]],
  [update, ["calendar.rescheduleAppointment", "calendar.rescheduleMeeting"]],
]);

export function calendarProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  const named = p.named === true;
  const prefix = named ? "/me/calendars/{calendar-id}" : "/me/calendar";
  const entity = named ? "me.calendars" : "me.calendar";
  const authority = named ? "calendar.named." : "calendar.";
  assert((named || p.named === undefined) && p.guard === "calendar" && t.id === authority + p.calendarAction && t.authority === t.id &&
    t.scope === "Calendars.ReadWrite" && t.version === "v1.0" && t.target === "me" && t.paging === "single",
  "invalid calendar authority");
  const first = t.preflights[0];
  assert(first && first.path === prefix, "missing calendar ownership check");
  assert.deepEqual(JSON.parse(first.preconditions), { match: "calendarId", owner: true, isDefaultCalendar: !named, canEdit: true });
  const checks = [{ sourceId: named ? "v1.0:me.GetCalendars" : "v1.0:me.GetCalendar", documentation: "calendar-get", scope: "Calendars.ReadBasic" }];
  const action = p.calendarAction;
  const calendarId = named ? { kind: "calendar.owned", from: ["calendar.personal.calendars"] }
    : { kind: "calendar.default", from: ["calendar.personal.default"] };
  if (action !== "appointment" && action !== "invite") {
    const event = t.preflights[1];
    const path = prefix + "/events/{event-id}";
    assert(event && event.path === path && p.ifMatch === true && p.timeZone === "UTC", "missing calendar event guard");
    if (action === "snoozeReminder" || action === "dismissReminder") {
      const view = t.preflights[2];
      const reminderId = "v1.0:api/user-reminderview.md#GET /me/reminderView(startDateTime='{}',endDateTime='{}')";
      assert(!named && p.role === "owner" && p.seriesMatch === undefined && p.occurrence === undefined &&
        p.sendResponse === undefined && p.status === 200 && t.effect === "write" && t.method === "POST" &&
        t.operationId === "me.calendar.events.event." + action && t.documentation === "event-" + action.toLowerCase() &&
        t.path === path + "/" + action && t.preflights.length === 3 && view?.operationId === reminderId &&
        view.path === "/me/reminderView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')" &&
        view.paging === "page" && t.preflights.every(r => r.target === "me" && r.version === "v1.0"),
      "invalid reminder action or lookup");
      assert.deepEqual(p.consumes, { calendarId, eventId: { kind: "calendar.reminderEvent", from: ["calendar.personal.reminders"] } });
      assert.deepEqual(p.fields, action === "snoozeReminder" ? ["newReminderTime"] : []);
      assert.deepEqual(JSON.parse(t.projection), []);
      assert.deepEqual(JSON.parse(event.preconditions), { match: "eventId", etag: true, singleInstance: true, isReminderOn: true });
      assert.deepEqual(JSON.parse(event.projection), ["id", "subject", "start", "end", "changeKey", "isReminderOn",
        "isDraft", "isCancelled", "isAllDay", "type", "seriesMasterId", "recurrence"]);
      assert.deepEqual(JSON.parse(view.projection), ["eventId", "eventSubject", "eventStartTime", "eventEndTime", "reminderFireTime", "changeKey"]);
      assert.deepEqual(JSON.parse(view.preconditions), {
        match: "eventId", unique: true, changeKey: true, triggered: true, timeZone: "UTC", complete: true,
      });
      return { topic: "Calendar", sourceId: "v1.0:" + t.operationId, effect: "update", checks: [...checks,
        { sourceId: "v1.0:me.calendar.GetEvents", documentation: "event-get", scope: "Calendars.Read" },
        { sourceId: reminderId, documentation: "user-reminderview", scope: "Calendars.ReadBasic", paging: "page" },
      ] };
    }
    const series = p.seriesMatch === true;
    assert(series || p.seriesMatch === undefined, "invalid occurrence guard");
    assert.deepEqual(p.occurrence, series ? { occurrenceId: named
      ? { kind: "calendar.namedInstance", from: ["calendar.personal.namedInstances"], parents: ["calendarId", "eventId"] }
      : { kind: "calendar.defaultInstance", from: ["calendar.personal.instances"], parents: ["eventId"] } } : undefined);
    assert.deepEqual(JSON.parse(event.preconditions), { match: "eventId", etag: true, recipientLimit: 5, seriesMaster: false,
      ...(series && { occurrenceMatch: "seriesMasterId" }) });
    assert.deepEqual(p.consumes, { calendarId,
      eventId: named
        ? { kind: "calendar.namedEvent", from: ["calendar.personal.namedEvents", "calendar.personal.namedView"], parents: ["calendarId"] }
        : { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] } });
    checks.push({ sourceId: "v1.0:" + entity + ".GetEvents", documentation: "event-get", scope: "Calendars.Read" });
    const response = ["accept", "decline", "tentativelyAccept"].includes(action);
    const cancel = action === "cancel";
    const remove = action === "deleteAppointment";
    const move = action === "rescheduleAppointment" || action === "rescheduleMeeting";
    assert((response || cancel || remove || move) && p.role === (response ? "attendee" : "organizer") &&
      p.sendResponse === (response ? true : undefined) &&
      t.effect === (remove || action === "rescheduleAppointment" ? "write" : "send") &&
      t.path === (move || remove ? path : path + "/" + action) &&
      t.method === (move ? "PATCH" : remove ? "DELETE" : "POST") && p.status === (move ? 200 : remove ? 204 : 202) &&
      t.documentation === "event-" + (move ? "update" : remove ? "delete" : action.toLowerCase()), "invalid calendar action");
    assert.deepEqual(p.fields, move ? ["startDateTime", "endDateTime"] : []);
    assert.deepEqual(JSON.parse(t.projection), move ? ["id", "start", "end", "attendees", "type", "isOrganizer", "isCancelled"] : []);
    const actions = named ? "me.calendars.calendar.events.event." : "me.calendar.events.event.";
    const sourceId = "v1.0:" + (move ? entity + ".UpdateEvents" : remove ? entity + ".DeleteEvents" : actions + action);
    assert.equal("v1.0:" + t.operationId, sourceId, "invalid calendar operation");
    const effect = move ? "update and potentially notify" : remove ? "delete and potentially notify" :
      cancel ? "cancel and notify" : "respond and potentially notify";
    return { topic: "Calendar", sourceId, effect, checks };
  }
  assert(p.seriesMatch === undefined && p.occurrence === undefined, "creation cannot target an occurrence");
  const invite = p.calendarAction === "invite";
  assert(t.method === "POST" && t.path === prefix + "/events" &&
    t.operationId === entity + ".CreateEvents" && t.documentation === "user-post-events" &&
    t.effect === (invite ? "send" : "write") && p.role === "owner" && p.status === 201 &&
    p.timeZone === "UTC" && p.pattern === "weekly" && p.attendeeType === (invite ? "required" : null),
  "invalid calendar creation");
  assert.deepEqual(p.consumes, { calendarId });
  assert.deepEqual(p.fields, ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])]);
  assert.deepEqual(JSON.parse(t.projection), ["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]);
  return { topic: "Calendar", effect: "create and potentially invite", sourceId: "v1.0:" + t.operationId, checks };
}
