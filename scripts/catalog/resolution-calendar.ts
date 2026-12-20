import assert from "node:assert/strict";
import type { Action } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const update = "v1.0:me.calendar.UpdateEvents";
const create = "v1.0:me.calendar.CreateEvents";
export const calendarPairs = new Map([
  [create, ["calendar.appointment", "calendar.invite"]],
  [update, ["calendar.rescheduleAppointment", "calendar.rescheduleMeeting"]],
]);

export function calendarProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  assert(p.guard === "calendar" && t.id === "calendar." + p.calendarAction && t.authority === t.id &&
    t.scope === "Calendars.ReadWrite" && t.version === "v1.0" && t.target === "me" && t.paging === "single",
  "invalid calendar authority");
  const first = t.preflights[0];
  assert(first && first.path === "/me/calendar", "missing default calendar check");
  assert.deepEqual(JSON.parse(first.preconditions), { match: "calendarId", owner: true, isDefaultCalendar: true, canEdit: true });
  const checks = [{ sourceId: "v1.0:me.GetCalendar", documentation: "calendar-get", scope: "Calendars.ReadBasic" }];
  const action = p.calendarAction;
  const calendarId = { kind: "calendar.default", from: ["calendar.personal.default"] };
  if (action !== "appointment" && action !== "invite") {
    const event = t.preflights[1];
    const path = "/me/calendar/events/{event-id}";
    assert(event && event.path === path && p.ifMatch === true && p.timeZone === "UTC", "missing calendar event guard");
    assert.deepEqual(JSON.parse(event.preconditions), { match: "eventId", etag: true, recipientLimit: 5, seriesMaster: false });
    assert.deepEqual(p.consumes, { calendarId,
      eventId: { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] } });
    checks.push({ sourceId: "v1.0:me.calendar.GetEvents", documentation: "event-get", scope: "Calendars.Read" });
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
    const sourceId = move ? update : remove ? "v1.0:me.calendar.DeleteEvents" : "v1.0:me.calendar.events.event." + action;
    assert.equal("v1.0:" + t.operationId, sourceId, "invalid calendar operation");
    const effect = move ? "update and potentially notify" : remove ? "delete and potentially notify" :
      cancel ? "cancel and notify" : "respond and potentially notify";
    return { topic: "Calendar", sourceId, effect, checks };
  }
  const invite = p.calendarAction === "invite";
  assert(t.method === "POST" && t.path === "/me/calendar/events" &&
    t.operationId === "me.calendar.CreateEvents" && t.documentation === "user-post-events" &&
    t.effect === (invite ? "send" : "write") && p.role === "owner" && p.status === 201 &&
    p.timeZone === "UTC" && p.pattern === "weekly" && p.attendeeType === (invite ? "required" : null),
  "invalid calendar creation");
  assert.deepEqual(p.consumes, { calendarId });
  assert.deepEqual(p.fields, ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])]);
  assert.deepEqual(JSON.parse(t.projection), ["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]);
  return { topic: "Calendar", effect: "create and potentially invite", sourceId: create, checks };
}
