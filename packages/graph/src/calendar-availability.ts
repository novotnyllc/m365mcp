import { z } from "zod";
import { calendarWindow, smtp, smtpList, windowDays } from "./calendar-guard.ts";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

const base = {
  source: "Calendar", topic: "calendar.availability", method: "POST", effect: "read", revision: "1", version: "v1.0",
} as const;
const owner = { target: "users", ownAvailability: true } as const;
const dates = { startDateTime: "dateTime", endDateTime: "dateTime" } as const;
const meeting = {
  ...base, meetingTimes: true, documentation: "user-findmeetingtimes", scope: "Calendars.Read.Shared",
  sideEffectFree: "findMeetingTimes suggests slots from attendee availability without creating an event or sending invitations.",
  args: { attendees: "smtpList", ...dates }, body: { attendees: "attendees", startDateTime: "startDateTime", endDateTime: "endDateTime" },
  paging: "single", fields: { meetingTimeSuggestions: [{ start: "string", end: "string" }] },
} as const;
const specs = [
  { ...meeting, op: "calendar.availability.suggestions", target: "me", operationId: "me.findMeetingTimes", path: "/me/findMeetingTimes" },
  { ...meeting, ...owner, op: "calendar.availability.selfSuggestions", operationId: "users.user.findMeetingTimes",
    path: "/users/{user-id}/findMeetingTimes" },
  { ...base, ...owner, schedule: true, op: "calendar.availability.selfSchedule", operationId: "users.user.calendar.getSchedule",
    path: "/users/{user-id}/calendar/getSchedule", scope: "Calendars.ReadBasic", documentation: "calendar-getschedule",
    sideEffectFree: "getSchedule checks free and busy slots without booking or inviting anyone.",
    args: { schedules: "smtpList", ...dates }, body: { schedules: "schedules", startTime: "startDateTime", endTime: "endDateTime" },
    paging: "page", fields: { scheduleId: "string", availabilityView: "string" } },
] as const;

export function availabilitySpecs() { return structuredClone(specs); }
export function validateAvailability(spec: ReadSpec) {
  const expected = specs.find(s => s.op === spec.op);
  if (!expected && !("ownAvailability" in spec || "meetingTimes" in spec) &&
    !/\/findMeetingTimes$/i.test(spec.path) && !/^\/users\/[^/]+\/calendar\/getSchedule$/i.test(spec.path)) return;
  const { label: _label, description: _description, terms: _terms, example: _example, ...wire } = spec;
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
    !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid calendar availability contract");
  }
}

const fixed = { isOrganizerOptional: false, meetingDuration: "PT30M", minimumAttendeePercentage: 100,
  maxCandidates: 5, returnSuggestionReasons: false } as const;
export const meetingPolicy = { ...fixed, maxDays: windowDays, maxAttendees: 5, activityDomain: "work",
  timeZone: "UTC", attendeeType: "required", requireFree: true } as const;
const duration = 30 * 60_000;

function verify(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}
function utcTime(raw: unknown) {
  verify(object(raw) && raw.timeZone === "UTC" && typeof raw.dateTime === "string" &&
    /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3}0{0,4})?$/.test(raw.dateTime) &&
    z.iso.datetime().safeParse(raw.dateTime + "Z").success);
  return Date.parse(raw.dateTime + "Z");
}

export function meetingQuery(args: Record<string, unknown>) {
  const { start, end } = calendarWindow(args);
  const selected = smtpList.safeParse(args.attendees);
  if (!selected.success || end - start < duration) throw new GraphError("invalid_arguments");
  const addresses = selected.data.map(a => a.toLowerCase());
  const utc = (time: number) => ({ dateTime: new Date(time).toISOString().slice(0, -1), timeZone: "UTC" });
  const body = JSON.stringify({
    attendees: selected.data.map(address => ({ type: "required", emailAddress: { address } })),
    timeConstraint: { activityDomain: "work", timeSlots: [{ start: utc(start), end: utc(end) }] }, ...fixed,
  });
  return {
    body,
    project(row: unknown) {
      verify(object(row) && Array.isArray(row.meetingTimeSuggestions) && row.meetingTimeSuggestions.length <= fixed.maxCandidates);
      const seen = new Set<number>();
      const times: { start: string; end: string }[] = [];
      for (const suggestion of row.meetingTimeSuggestions) {
        verify(object(suggestion) && object(suggestion.meetingTimeSlot) && Array.isArray(suggestion.attendeeAvailability));
        const from = utcTime(suggestion.meetingTimeSlot.start);
        const to = utcTime(suggestion.meetingTimeSlot.end);
        verify(from >= start && to <= end && to - from === duration && !seen.has(from));
        seen.add(from);
        const required = new Set(addresses);
        let free = suggestion.organizerAvailability === "free" && suggestion.confidence === 100;
        for (const item of suggestion.attendeeAvailability) {
          verify(object(item) && object(item.attendee) && object(item.attendee.emailAddress));
          const address = item.attendee.emailAddress.address;
          verify(typeof address === "string" && smtp.safeParse(address).success && required.delete(address.toLowerCase()));
          if (item.availability !== "free") free = false;
        }
        verify(!required.size);
        if (free) times.push({ start: new Date(from).toISOString(), end: new Date(to).toISOString() });
      }
      return { meetingTimeSuggestions: times };
    },
  };
}
