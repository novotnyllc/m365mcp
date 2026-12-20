import type { ReadSpec } from "./contracts.ts";
import { recurrence, summary } from "./calendar-fields.ts";
import { GraphError, object } from "./mail.ts";
import { ordinary } from "./shared-calendar.ts";

const group = {
  target: "groups", method: "GET", effect: "read", revision: "1", version: "v1.0", groupMail: true,
  args: { groupId: "guid" }, ids: { "group-id": "groupId" }, scope: "Group.Read.All",
  consumes: { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } },
} as const;
const path = "/groups/{group-id}";
const event = { ...summary, showAs: "string", recurrence: { nullable: recurrence } } as const;
const { id: _id, ...visible } = summary;
const calendar = {
  ...group, op: "calendar.membership.primary", path: path + "/calendar", operationId: "groups.GetCalendar",
  documentation: "calendar-get", paging: "single", fields: { name: "string", color: "string" },
} as const;
const view = {
  ...group, op: "calendar.membership.view", path: path + "/calendarView", operationId: "groups.ListCalendarView",
  documentation: "group-list-calendarview", paging: "page", calendarWindow: true,
  args: { ...group.args, startDateTime: "dateTime", endDateTime: "dateTime" },
  fields: { ...visible, originalStart: { optional: { nullable: "string" } } },
} as const;

// Keep the mailbox and default-calendar selectors and their references disjoint.
const events = [
  { root: path, id: "groups", list: "calendar.membership.events", item: "calendar.membership.event" },
  { root: path + "/calendar", id: "groups.calendar", list: "calendar.membership.defaultEvents", item: "calendar.membership.defaultEvent" },
].flatMap(({ root, id, list, item }) => [
  { ...group, path: root + "/events", op: list, operationId: id + ".ListEvents", documentation: "group-list-events",
    paging: "page", fields: summary, produces: { field: "id", kind: list } },
  { ...group, path: root + "/events/{event-id}", op: item, operationId: id + ".GetEvents", documentation: "group-get-event",
    args: { ...group.args, eventId: "id" }, ids: { ...group.ids, "event-id": "eventId" },
    consumes: { ...group.consumes, eventId: { kind: list, from: [list], parents: ["groupId"] } },
    paging: "single", fields: event },
] as const);
const specs = [calendar, view, ...events];
export function groupCalendarSpecs() { return structuredClone(specs); }

export function groupCalendarPolicy(spec: ReadSpec) {
  const { label: _label, description: _description, terms: _terms, example: _example, topic, source, ...wire } = spec;
  const expected = specs.find(s => s.op === spec.op);
  if (!expected || source !== "Calendar" || topic !== "calendar.membership" ||
    Object.keys(wire).length !== Object.keys(expected).length ||
    !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid group calendar contract");
  }
  return {
    select: expected === calendar ? undefined : ["sensitivity"],
    check(data: Record<string, unknown>, args: Record<string, unknown>) {
      if (expected === calendar) return;
      if (expected.paging === "single") {
        if (!ordinary(data)) throw new GraphError("unavailable");
        return;
      }
      if (!Array.isArray(data.value) || data.value.length > (typeof args.limit === "number" ? args.limit : 5)) {
        throw new GraphError("provider_error");
      }
      const safe = data.value.filter(ordinary);
      if (expected === view && !safe.every(row => object(row) &&
          (row.type === "singleInstance" || row.type === "exception" || row.type === "occurrence"))) {
        throw new GraphError("provider_error");
      }
      data.value = safe;
    },
  };
}
