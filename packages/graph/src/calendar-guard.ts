import type { ReadSpec } from "./contracts.ts";
import { z } from "zod";
import { GraphError, object } from "./mail.ts";

export const smtp = z.string().max(254).regex(/^[A-Za-z0-9_+-]+(?:\.[A-Za-z0-9_+-]+)*@(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?\.)+[A-Za-z]{2,63}$/)
  .refine(address => address.indexOf("@") <= 64);
export const smtpList = z.array(smtp).min(1).max(5).refine(values =>
  new Set(values.map(value => value.toLowerCase())).size === values.length);
export const calendarChecks = ["isSharedWithMe", "canShare", "isDefaultCalendar"] as const;
export const windowDays = 31;
export const schedulePolicy = { availabilityViewInterval: 30, timeZone: "UTC", maxDays: windowDays, maxSchedules: 5 } as const;

function instant(value: unknown) {
  if (typeof value !== "string" || value.length > 29 || /\.\d{4}/.test(value)) throw new GraphError("invalid_arguments");
  const time = Date.parse(value);
  if (!Number.isFinite(time) || !/^\d{4}-/.test(new Date(time).toISOString())) throw new GraphError("invalid_arguments");
  return time;
}

// Both inputs have already passed strict ISO 8601 validation with a required offset.
export function calendarWindow(args: Record<string, unknown>, utc = false) {
  if (utc && ![args.startDateTime, args.endDateTime].every(value => typeof value === "string" &&
      /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z$/.test(value))) throw new GraphError("invalid_arguments");
  const start = instant(args.startDateTime);
  const end = instant(args.endDateTime);
  if (end <= start || end - start > windowDays * 86_400_000) throw new GraphError("invalid_arguments");
  return { start, end };
}

export function scheduleQuery(args: Record<string, unknown>) {
  const { start, end } = calendarWindow(args);
  const { availabilityViewInterval, timeZone } = schedulePolicy;
  const slots = (end - start) / (availabilityViewInterval * 60_000);
  const addresses = smtpList.safeParse(args.schedules);
  if (!addresses.success || !Number.isInteger(slots)) throw new GraphError("invalid_arguments");
  const schedules = addresses.data;
  const utc = (time: number) => ({ dateTime: new Date(time).toISOString().slice(0, -1), timeZone });
  return {
    body: JSON.stringify({ schedules, startTime: utc(start), endTime: utc(end), availabilityViewInterval }),
    size: schedules.length,
    order(rows: unknown[]) {
      if (rows.length !== schedules.length) throw new GraphError("provider_error");
      return schedules.map(scheduleId => {
        const row = rows.find(candidate => object(candidate) && typeof candidate.scheduleId === "string" && smtp.safeParse(candidate.scheduleId).success &&
          candidate.scheduleId.toLowerCase() === scheduleId.toLowerCase());
        if (!object(row) || row.error != null || typeof row.availabilityView !== "string" ||
            row.availabilityView.length !== slots || !/^[0-3]+$/.test(row.availabilityView)) {
          throw new GraphError("provider_error");
        }
        return { scheduleId, availabilityView: row.availabilityView };
      });
    },
  };
}

// Only a calendar's creator can share it. A missing sharing marker alone does not prove ownership.
export function namedCalendar(row: unknown, shared: boolean) {
  if (!object(row) || calendarChecks.some(key => typeof row[key] !== "boolean")) throw new GraphError("provider_error");
  return row.isSharedWithMe === shared && row.canShare === !shared && row.isDefaultCalendar === false;
}

const groupCalendar = "/me/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}";
export const occurrenceSegment = "occurrencesView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')";
export const typedReminderSegment = "reminderView(StartDateTime='{StartDateTime}',EndDateTime='{EndDateTime}')";
export const reminderSegment = "reminderView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')";
export const reminderPath = "/me/" + reminderSegment;
export const reminderSource = "v1.0:api/user-reminderview.md#GET /me/reminderView(startDateTime='{}',endDateTime='{}')";

// The pinned example uses quoted UTC dates with seven fractional digits.
// Validate the complete interval before inserting either literal.
export function reminderLiteral(value: unknown) {
  return new Date(instant(value)).toISOString().replace(/Z$/, "0000");
}

const occurrencePath = "/me/settings/workHoursAndLocations/" + occurrenceSegment;
const defaultOrNamed = /^\/me\/(?:calendar|calendars\/\{[\w-]+\})\/(?:calendarView|events\/\{[\w-]+\}\/instances)$/;

export function windowPath(spec: ReadSpec) {
  const groupView = spec.path === groupCalendar + "/calendarView";
  const instances = spec.path === groupCalendar + "/events/{event-id}/instances";
  const hours = spec.path === occurrencePath;
  const reminders = spec.path === reminderPath || spec.op === "calendar.personal.reminders" ||
    spec.produces?.kind === "calendar.reminderEvent";
  const reserved = ["calendar.groups.view", "calendar.groups.instances", "calendar.work.occurrences"].includes(spec.op);
  if (!groupView && !instances && !hours && !reminders && !reserved && !("calendarWindow" in spec)) return;
  const fail = () => { throw new Error("Invalid calendar window"); };
  // groupCalendarPolicy requires this exact scope, protected group and bounded query.
  if (spec.method === "GET" && spec.groupMail && spec.op === "calendar.membership.view") return "query";
  // sharedCalendar separately closes the paths, fields and protected parent chain.
  if (spec.method === "GET" && spec.sharedResource === "calendar" && spec.calendarWindow === true &&
      spec.paging === "page" && spec.args?.startDateTime === "dateTime" && spec.args.endDateTime === "dateTime" &&
      (spec.op === "calendar.shared.view" && spec.path === "/users/{user-id}/calendar/calendarView" ||
       spec.op === "calendar.shared.instances" && spec.path === "/users/{user-id}/calendar/events/{event-id}/instances")) return "query";
  if (spec.method !== "GET" || spec.calendarWindow !== true || spec.paging !== "page" ||
      spec.args?.startDateTime !== "dateTime" || spec.args.endDateTime !== "dateTime" ||
      !Object.values(spec.ids ?? {}).every(key => spec.args?.[key] === "id" && spec.consumes?.[key])) return fail();
  if (spec.op === "calendar.self.reminders" || spec.op === "calendar.mailbox.reminders") return "utc";
  if (spec.ownCalendar || spec.op === "calendar.mailbox.instances" || spec.op === "calendar.mailbox.view") return "query";
  if (spec.outlookDelta === "calendar" && spec.path.endsWith("/calendarView/delta")) return "query";
  if (reminders) {
    const time = { dateTime: "string", timeZone: "string" };
    const fields = { eventId: "id", eventSubject: { nullable: "string" }, eventStartTime: time, eventEndTime: time, reminderFireTime: time };
    if (spec.path !== reminderPath || spec.op !== "calendar.personal.reminders" || spec.operationId !== reminderSource ||
        spec.documentation !== "user-reminderview" || spec.version !== "v1.0" || spec.scope !== "Calendars.ReadBasic" ||
        !spec.skipSelect || !spec.skipTop || spec.filter || spec.matchArgs || spec.expandParent || spec.consumes || spec.ids ||
        spec.produces?.field !== "eventId" || spec.produces.kind !== "calendar.reminderEvent" ||
        Object.keys(spec.args).length !== 2 || JSON.stringify(spec.fields) !== JSON.stringify(fields)) return fail();
    return "utc";
  }
  if (!reserved && defaultOrNamed.test(spec.path)) return "query";
  if (spec.version !== "v1.0" || spec.skipSelect || spec.skipTop || spec.filter || spec.matchArgs) return fail();
  if (hours) {
    const time = { dateTime: "string", timeZone: "string" };
    if (spec.op !== "calendar.work.occurrences" || spec.scope !== "Calendars.Read" ||
        spec.operationId !== "me.settings.workHoursAndLocations.occurrencesView" ||
        spec.documentation !== "workhoursandlocationssetting-occurrencesview" || spec.produces || spec.consumes ||
        JSON.stringify(spec.fields) !== JSON.stringify({ start: time, end: time, workLocationType: "string" })) return fail();
    return "utc";
  }

  const calendarGroupId = { kind: "calendar.group", from: ["calendar.groups.list"] };
  const calendarId = { kind: "calendar.groupOwned", from: ["calendar.groups.calendars"], parents: ["calendarGroupId"] };
  const eventId = { kind: "calendar.groupEvent", from: ["calendar.groups.events", "calendar.groups.view"],
    parents: ["calendarGroupId", "calendarId"] };
  if (!(groupView || instances) || spec.scope !== "Calendars.ReadBasic" ||
      spec.op !== (instances ? "calendar.groups.instances" : "calendar.groups.view") ||
      spec.operationId !== "me.calendarGroups.calendars." + (instances ? "events.ListInstances" : "ListCalendarView") ||
      spec.documentation !== (instances ? "event-list-instances" : "calendar-list-calendarview") ||
      spec.ids?.["calendarGroup-id"] !== "calendarGroupId" || spec.ids["calendar-id"] !== "calendarId" ||
      (instances && spec.ids["event-id"] !== "eventId") || spec.produces?.field !== "id" ||
      spec.produces.kind !== (instances ? "calendar.groupInstance" : "calendar.groupEvent") ||
      JSON.stringify(spec.consumes) !== JSON.stringify(instances ? { calendarGroupId, calendarId, eventId } :
        { calendarGroupId, calendarId })) return fail();
  return "query";
}
