import { createHash } from "node:crypto";
import { smtp } from "./calendar-guard.ts";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

type Row = Record<string, unknown>;
type CalendarGuard = {
  select: readonly string[];
  helpers?: readonly unknown[];
  probe?(args: Row, mail: string, get: (url: string) => Promise<Row>): Promise<string>;
  check(data: Row, args: Row, mail: string): void;
};

const calendar = "/users/{user-id}/calendar";
const primary = "calendar.shared.primary";
const list = "calendar.shared.events";
const detail = "calendar.shared.event";
const scope = "Calendars.Read.Shared";
const checks = ["owner", "canShare", "isDefaultCalendar", "isSharedWithMe"];
const helper = {
  operationId: "users.GetCalendar", method: "GET", version: "v1.0", path: calendar, documentation: "calendar-get",
  scope, authority: primary, body: null, select: ["id", "canViewPrivateItems", ...checks],
} as const;

function provider(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

// The Outlook sharing marker alone cannot prove or disprove delegation.
// Exchange must authorize the direct owner path. Bind that response to the
// directory member and check the same primary calendar around every page.
function primaryStamp(row: Row, mail: string) {
  provider(!Object.hasOwn(row, "@odata.nextLink") && !Object.hasOwn(row, "@odata.deltaLink") &&
    identifiers.id.safeParse(row.id).success && row.isDefaultCalendar === true && row.canShare === false &&
    typeof row.isSharedWithMe === "boolean" && typeof row.canViewPrivateItems === "boolean" &&
    object(row.owner) && typeof row.owner.address === "string" && smtp.safeParse(mail).success &&
    row.owner.address.toLowerCase() === mail.toLowerCase());
  return createHash("sha256").update(JSON.stringify([row.id, row.owner.address, row.isSharedWithMe,
    row.canViewPrivateItems])).digest("base64url");
}

async function probe(args: Row, mail: string, get: (url: string) => Promise<Row>) {
  const { userId, calendarId } = args;
  if (typeof userId !== "string" || !identifiers.guid.safeParse(userId).success ||
      !identifiers.id.safeParse(calendarId).success) throw new GraphError("invalid_arguments");
  const url = new URL("https://graph.microsoft.com/v1.0/users/" + userId + "/calendar");
  url.searchParams.set("$select", helper.select.join(","));
  const row = await get(url.href);
  provider(row.id === calendarId);
  return primaryStamp(row, mail);
}

// Omit private event content and references even for a delegate who can see
// private items. An empty filtered page can still have a continuation.
export function ordinary(row: unknown) {
  provider(object(row));
  switch (row.sensitivity) {
    case "normal": return true;
    case "personal":
    case "private":
    case "confidential": return false;
    default: throw new GraphError("provider_error");
  }
}

const time = { dateTime: "string", timeZone: "string" };
const summary = { id: "id", subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean", isCancelled: "boolean" };

function same(a: unknown, b: unknown) {
  return JSON.stringify(a) === JSON.stringify(b);
}

export function sharedCalendar(spec: ReadSpec): CalendarGuard {
  const root = spec.op === primary;
  const single = spec.op === detail;
  const instances = spec.op === "calendar.shared.instances";
  const range = instances || spec.op === "calendar.shared.view";
  const child = single || instances;
  const path = range ? calendar + (instances ? "/events/{event-id}/instances" : "/calendarView") :
    root ? calendar : calendar + (single ? "/events/{event-id}" : "/events");
  const fields = range ? { subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean",
    isCancelled: "boolean", originalStart: { optional: { nullable: "string" } } } : root ? { id: "id", name: "string", canViewPrivateItems: "boolean" } :
    single ? { ...summary, showAs: "string", originalStart: { optional: { nullable: "string" } } } : summary;
  const consumes = {
    userId: { kind: "calendar.sharedPeer", from: ["calendar.shared.lookup"] },
    ...(!root && { calendarId: { kind: "calendar.sharedPrimary", from: [primary], parents: ["userId"] } }),
    ...(child && { eventId: { kind: "calendar.sharedEvent", from: [list], parents: ["userId", "calendarId"] } }),
  };
  const operationId = range ? (instances ? "users.calendar.events.ListInstances" : "users.calendar.ListCalendarView") :
    root ? helper.operationId : single ? "users.calendar.GetEvents" : "users.calendar.ListEvents";
  const documentation = range ? (instances ? "event-list-instances" : "calendar-list-calendarview") :
    root ? helper.documentation : single ? "event-get" : "calendar-list-events";
  if (!(root || single || range || spec.op === list) || spec.method !== "GET" ||
      !("sharedResource" in spec) || spec.sharedResource !== "calendar" ||
      spec.path !== path || spec.scope !== scope || spec.version !== "v1.0" || spec.target !== "users" ||
      spec.topic !== "calendar.shared" || spec.source !== "Calendar" || spec.effect !== "read" ||
      spec.operationId !== operationId || spec.documentation !== documentation || spec.calendarWindow !== (range ? true : undefined) ||
      spec.paging !== (root || single ? "single" : "page") || spec.filter || spec.skipTop || spec.skipSelect ||
      spec.pagingKey || spec.expandParent || spec.matchArgs || !same(spec.fields, fields) ||
      !same(spec.ids, { "user-id": "userId", ...(child && { "event-id": "eventId" }) }) ||
      !same(spec.args, { userId: "guid", ...(!root && { calendarId: "id" }), ...(child && { eventId: "id" }),
        ...(range && { startDateTime: "dateTime", endDateTime: "dateTime" }) }) ||
      !same(spec.consumes, consumes) ||
      !same(spec.produces, single || range ? undefined : { field: "id", kind: root ? "calendar.sharedPrimary" : "calendar.sharedEvent" })) {
    throw new Error("Invalid delegated calendar contract");
  }
  if (root) return { select: checks, check(data, _, mail) { primaryStamp(data, mail); } };
  return {
    select: instances ? ["sensitivity", "seriesMasterId"] : ["sensitivity"], helpers: [{ ...helper, consumer: spec.operationId }], probe,
    check(data, args) {
      if (single) {
        if (!ordinary(data)) throw new GraphError("unavailable");
        return;
      }
      provider(Array.isArray(data.value) && data.value.length <= (typeof args.limit === "number" ? args.limit : 5));
      const visible = data.value.filter(ordinary);
      if (range) for (const row of visible) {
        provider(object(row) && (row.type === "occurrence" || row.type === "exception" || !instances && row.type === "singleInstance"));
        if (instances) provider(typeof args.eventId === "string" && row.seriesMasterId === args.eventId);
      }
      data.value = visible;
    },
  };
}
