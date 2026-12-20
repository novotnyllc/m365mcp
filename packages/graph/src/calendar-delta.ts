import { createHmac } from "node:crypto";
import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, id, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const text = { nullable: "string" } as const;
const time = { nullable: { dateTime: "string", timeZone: "string" } } as const;
const marker = { marker: "string", removed: "boolean" } as const;
const times = { ...marker, type: text, start: time, end: time } as const;
const view = { ...times, subject: text, originalStart: text, isCancelled: { nullable: "boolean" } } as const;
const calendar = { ...marker, name: text, color: text } as const;
// The signed-in /users selector uses only grant.identity.oid. profile.ts
// checks GET /me.id against that OID. references.ts binds each /me issuer
// to the same tenant, actor and grant, including the exact group parent.
// The user-get and event-delta pages document these user selectors. Neither
// a caller-provided user nor a shared-calendar issuer is interchangeable.
const named = {
  args: { calendarId: "id" }, ids: { "calendar-id": "calendarId" },
  consumes: { calendarId: { kind: "calendar.owned", from: ["calendar.personal.calendars"] } },
} as const;
const group = {
  args: { calendarGroupId: "id", calendarId: "id" },
  ids: { "calendarGroup-id": "calendarGroupId", "calendar-id": "calendarId" },
  consumes: {
    calendarGroupId: { kind: "calendar.group", from: ["calendar.groups.list"] },
    calendarId: { kind: "calendar.groupOwned", from: ["calendar.groups.calendars"], parents: ["calendarGroupId"] },
  },
} as const;
const dates = { startDateTime: "dateTime", endDateTime: "dateTime" } as const;
const events = { version: "beta", skipSelect: true, fields: times } as const;
const range = { skipSelect: true, fields: view, calendarWindow: true } as const;

// The event-delta API distinguishes all calendars in the mailbox from the
// default calendar. Only the two view routes expand occurrences and exceptions.
const routes = [
  { key: "calendars", suffix: "/calendars/delta", version: "v1.0", fields: calendar },
  { key: "mailboxEvents", suffix: "/events/delta", ...events },
  { key: "defaultEvents", suffix: "/calendar/events/delta", ...events },
  { key: "namedEvents", suffix: "/calendars/{calendar-id}/events/delta", ...events, ...named },
  { key: "groupedEvents", suffix: "/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}/events/delta", ...events, ...group },
  { key: "view", suffix: "/calendarView/delta", version: "v1.0", ...range, args: dates },
  { key: "namedView", suffix: "/calendars/{calendar-id}/calendarView/delta", version: "beta",
    ...range, ...named, args: { ...named.args, ...dates } },
] as const;

const specs = (["me", "users"] as const).flatMap(target => routes.map(({ key, suffix, ...wire }) => {
  const self = target === "users";
  const path = (self ? "/users/{user-id}" : "/me") + suffix;
  const documentation = key === "calendars" ? "calendar-delta" : "event-delta";
  const operationId = wire.version + ":api/" + documentation + ".md#GET " + path.replace(/\{[\w-]+\}/g, "{}");
  return {
    key, descriptor: {
      method: "GET", effect: "read", revision: "1", scope: "Calendars.ReadBasic", source: "Calendar",
      op: (self ? "calendar.selfDelta." : "calendar.delta.") + key, target, path, documentation, operationId,
      topic: key === "groupedEvents" ? "calendar.groups" : "calendar.personal",
      paging: "page", pagingKey: "$skiptoken", skipTop: true, outlookDelta: "calendar", ...wire,
      ...(self && { ownCalendar: true as const }),
    } as const,
  };
}));

export function calendarDeltaSpecs() { return structuredClone(specs); }

export function validateCalendarDelta(spec: ReadSpec) {
  const { label: _label, example: _example, terms: _terms, description: _description, ...wire } = spec;
  const expected = specs.find(entry => entry.descriptor.op === spec.op)?.descriptor;
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid calendar delta contract");
  }
  return expected.documentation === "calendar-delta" ? ["id", "name", "color"] : undefined;
}

function verify(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

// The preview event sample capitalizes both timestamp properties. Neither
// form may supply a second, conflicting timestamp or a different time zone.
function timestamp(raw: unknown) {
  verify(object(raw));
  const legacy = Object.hasOwn(raw, "DateTime") || Object.hasOwn(raw, "TimeZone");
  if (legacy) verify(!Object.hasOwn(raw, "dateTime") && !Object.hasOwn(raw, "timeZone"));
  const dateTime = legacy ? raw.DateTime : raw.dateTime;
  const timeZone = legacy ? raw.TimeZone : raw.timeZone;
  verify(timeZone === "UTC" && typeof dateTime === "string" && dateTime.length <= 27 &&
    z.iso.datetime().safeParse(dateTime + "Z").success);
  return { dateTime, timeZone };
}

export function calendarDeltaRow(op: string, row: unknown, series: string) {
  const key = specs.find(entry => entry.descriptor.op === op)?.key;
  verify(key && identifiers.guid.safeParse(series).success && object(row) && typeof row.id === "string" && id.test(row.id));
  const entity = key === "calendars" ? "calendar" : "event";
  if (Object.hasOwn(row, "@odata.type")) verify(row["@odata.type"] === "#microsoft.graph." + entity ||
    row["@odata.type"] === "microsoft.graph." + entity);
  const removed = Object.hasOwn(row, "@removed");
  const result = {
    marker: "change_" + createHmac("sha256", series).update(JSON.stringify([op, row.id])).digest("base64url"), removed,
  };
  if (removed) {
    const reason = row["@removed"];
    verify(object(reason) && reason.reason === "deleted" && Object.keys(reason).length === 1);
    // Even if a tombstone includes stale data, disclose only the opaque marker.
    if (entity === "calendar") return { ...result, name: null, color: null };
    return { ...result, type: null, start: null, end: null, subject: null, originalStart: null, isCancelled: null };
  }
  if (entity === "calendar") {
    verify(typeof row.name === "string" && typeof row.color === "string");
    return { ...result, name: row.name, color: row.color };
  }
  const expanded = key === "view" || key === "namedView";
  const type = row.type;
  verify(type === "singleInstance" || (expanded ? type === "occurrence" || type === "exception" : type === "seriesMaster"));
  const item = { ...result, type, start: timestamp(row.start), end: timestamp(row.end) };
  if (!expanded) return item;
  const originalStart = row.originalStart ?? null;
  verify(typeof row.isCancelled === "boolean" &&
    (type === "singleInstance" ? originalStart === null : z.iso.datetime().safeParse(originalStart).success));
  return { ...item, subject: row.subject, originalStart, isCancelled: row.isCancelled };
}
