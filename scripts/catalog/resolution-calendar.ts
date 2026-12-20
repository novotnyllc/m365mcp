import assert from "node:assert/strict";
import type { Action } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const create = "v1.0:me.calendar.CreateEvents";
export const calendarPairs = new Map([[create, ["calendar.appointment", "calendar.invite"]]]);

export function calendarProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  assert(p.guard === "calendar" && t.id === "calendar." + p.calendarAction && t.authority === t.id &&
    t.scope === "Calendars.ReadWrite" && t.version === "v1.0" && t.target === "me" && t.paging === "single",
  "invalid calendar authority");
  const first = t.preflights[0];
  assert(first && first.path === "/me/calendar", "missing default calendar check");
  assert.deepEqual(JSON.parse(first.preconditions), { match: "calendarId", owner: true, isDefaultCalendar: true, canEdit: true });
  const checks = [{ sourceId: "v1.0:me.GetCalendar", documentation: "calendar-get", scope: "Calendars.ReadBasic" }];
  const invite = p.calendarAction === "invite";
  assert((invite || p.calendarAction === "appointment") && t.method === "POST" && t.path === "/me/calendar/events" &&
    t.operationId === "me.calendar.CreateEvents" && t.documentation === "user-post-events" &&
    t.effect === (invite ? "send" : "write") && p.role === "owner" && p.status === 201 &&
    p.timeZone === "UTC" && p.pattern === "weekly" && p.attendeeType === (invite ? "required" : null),
  "invalid calendar creation");
  assert.deepEqual(p.consumes, { calendarId: { kind: "calendar.default", from: ["calendar.personal.default"] } });
  assert.deepEqual(p.fields, ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])]);
  assert.deepEqual(JSON.parse(t.projection), ["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]);
  return { topic: "Calendar", effect: "create and potentially invite", sourceId: create, checks };
}
