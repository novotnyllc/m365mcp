import type { ReadSpec } from "./contracts.ts";
import { typedReminderSegment } from "./calendar-guard.ts";
import { calendar, groupFields, summary, detail, occurrence, time } from "./calendar-fields.ts";

const base = {
  method: "GET", effect: "read", revision: "1", scope: "Calendars.ReadBasic", source: "Calendar",
  topic: "calendar.personal", paging: "page", version: "v1.0",
} as const;
const self = { ...base, target: "users", ownCalendar: true } as const;
const user = "/users/{user-id}";
const groups = user + "/calendarGroups";
const group = groups + "/{calendarGroup-id}";
const owned = user + "/calendars";
const grouped = group + "/calendars";
const inGroup = {
  args: { calendarGroupId: "id" }, ids: { "calendarGroup-id": "calendarGroupId" },
  consumes: { calendarGroupId: { kind: "calendar.self.groups", from: ["calendar.self.groups"] } },
} as const;
const named = {
  args: { calendarId: "id" }, ids: { "calendar-id": "calendarId" },
  consumes: { calendarId: { kind: "calendar.self.calendars", from: ["calendar.self.calendars"] } },
} as const;
const inGrouped = {
  args: { ...inGroup.args, ...named.args }, ids: { ...inGroup.ids, ...named.ids },
  consumes: { ...inGroup.consumes, calendarId: {
    kind: "calendar.self.groupCalendars", from: ["calendar.self.groupCalendars"], parents: ["calendarGroupId"],
  } },
} as const;
const produce = (kind: string) => ({ field: "id", kind });
const groupBase = { ...self, topic: "calendar.groups" } as const;
const dates = { startDateTime: "dateTime", endDateTime: "dateTime" } as const;
const window = { calendarWindow: true, fields: occurrence } as const;
const files = { revision: "2", documentation: "event-list-attachments", scope: "Calendars.Read",
  fields: { name: "string", contentType: { nullable: "string" }, size: "number", isInline: "boolean" } } as const;
const { id: _id, ...viewSummary } = occurrence;
const reminders = { calendarWindow: true, documentation: "user-reminderview", args: dates, skipSelect: true, skipTop: true,
  fields: { eventSubject: { nullable: "string" }, eventStartTime: { nullable: time },
    eventEndTime: { nullable: time }, reminderFireTime: { nullable: time } } } as const;
const permission = { ...self, topic: "calendar.permissions" } as const;
const role = { id: "id", emailAddress: { name: { nullable: "string" } }, role: "string", isInsideOrganization: "boolean" } as const;
const permissions = user + "/calendar/calendarPermissions";
const eventPermission = { ...permission, args: { eventId: "id" }, ids: { "event-id": "eventId" },
  consumes: { eventId: { kind: "calendar.self.mailbox.events", from: ["calendar.self.mailbox.events"] } } } as const;
const eventAccess = user + "/events/{event-id}/calendar/calendarPermissions";
const owners = [
  { ...eventPermission, op: "calendar.self.eventPermissions", documentation: "calendar-list-calendarpermissions",
    operationId: "v1.0:api/calendar-list-calendarpermissions.md#GET /users/{}/events/{}/calendar/calendarPermissions",
    path: eventAccess, fields: role, produces: produce("calendar.self.eventPermissions") },
  { ...eventPermission, op: "calendar.self.eventPermission", documentation: "calendarpermission-get", paging: "single",
    operationId: "v1.0:api/calendarpermission-get.md#GET /users/{}/events/{}/calendar/calendarPermissions/{}",
    path: eventAccess + "/{calendarPermission-id}",
    args: { ...eventPermission.args, permissionId: "id" }, ids: { ...eventPermission.ids, "calendarPermission-id": "permissionId" },
    consumes: { ...eventPermission.consumes, permissionId: { kind: "calendar.self.eventPermissions",
      from: ["calendar.self.eventPermissions"], parents: ["eventId"] } },
    fields: { ...role, isRemovable: "boolean", allowedRoles: ["string"] } },
  { ...permission, op: "calendar.self.permissions", operationId: "users.calendar.ListCalendarPermissions",
    path: permissions, documentation: "calendar-list-calendarpermissions", fields: role, produces: produce("calendar.self.permissions") },
  { ...permission, op: "calendar.self.permission", operationId: "users.calendar.GetCalendarPermissions",
    path: permissions + "/{calendarPermission-id}", documentation: "calendarpermission-get", paging: "single",
    args: { permissionId: "id" }, ids: { "calendarPermission-id": "permissionId" },
    consumes: { permissionId: { kind: "calendar.self.permissions", from: ["calendar.self.permissions"] } },
    fields: { ...role, isRemovable: "boolean", allowedRoles: ["string"] } },
  { ...base, ...reminders, target: "me", op: "calendar.mailbox.reminders", path: "/me/" + typedReminderSegment,
    operationId: "me.reminderView" },
  { ...self, ...reminders, op: "calendar.self.reminders", path: user + "/" + typedReminderSegment,
    operationId: "users.user.reminderView" },
  { ...base, target: "me", calendarWindow: true, op: "calendar.mailbox.view", path: "/me/calendarView",
    operationId: "me.ListCalendarView", documentation: "user-list-calendarview", args: dates, fields: viewSummary },
  { ...groupBase, op: "calendar.self.groups", path: groups, operationId: "users.ListCalendarGroups",
    documentation: "user-list-calendargroups", fields: groupFields, produces: produce("calendar.self.groups") },
  { ...groupBase, ...inGroup, op: "calendar.self.group", path: group, operationId: "users.GetCalendarGroups",
    documentation: "calendargroup-get", fields: groupFields, paging: "single" },
  { ...groupBase, ...inGroup, op: "calendar.self.groupCalendars", path: grouped, operationId: "users.calendarGroups.ListCalendars",
    documentation: "calendargroup-list-calendars", calendarShared: false, fields: calendar, produces: produce("calendar.self.groupCalendars") },
  { ...groupBase, ...inGrouped, revision: "2", op: "calendar.self.groupCalendar", path: grouped + "/{calendar-id}",
    operationId: "users.calendarGroups.GetCalendars", documentation: "calendar-get", fields: calendar, paging: "single" },
  { ...self, op: "calendar.self.calendars", path: owned, operationId: "users.ListCalendars",
    documentation: "user-list-calendars", calendarShared: false, fields: calendar, produces: produce("calendar.self.calendars") },
  { ...self, ...named, revision: "2", op: "calendar.self.calendar", path: owned + "/{calendar-id}", operationId: "users.GetCalendars",
    documentation: "calendar-get", fields: calendar, paging: "single" },
  { ...self, version: "beta", op: "calendar.self.primary", path: user + "/calendar", operationId: "users.GetCalendar",
    documentation: "calendar-get", fields: calendar, paging: "single", produces: produce("calendar.self.primary") },
  { ...self, ...window, op: "calendar.self.view", path: user + "/calendarView", operationId: "users.ListCalendarView",
    documentation: "user-list-calendarview", args: dates, produces: produce("calendar.self.view") },
] as const;

// The v1.0 /users/{id}/calendar routes already have dedicated shared-member
// contracts. The beta routes below bind only the signed-in user's object ID.
const scopes = [
  { prefix: "calendar.mailbox", owner: { ...base, target: "me" }, path: "/me", id: "me", parent: undefined },
  { prefix: "calendar.self.mailbox", owner: self, path: user, id: "users", parent: undefined },
  { prefix: "calendar.self.default", owner: { ...self, version: "beta" }, path: user + "/calendar", id: "users.calendar", parent: undefined },
  { prefix: "calendar.self.named", owner: self, path: owned + "/{calendar-id}", id: "users.calendars", parent: named },
  { prefix: "calendar.self.grouped", owner: groupBase, path: grouped + "/{calendar-id}", id: "users.calendarGroups.calendars", parent: inGrouped },
] as const;
const events = scopes.flatMap(({ prefix, owner, path, id, parent }) => {
  const list = prefix + ".events";
  const view = prefix + ".view";
  const mailbox = prefix.endsWith(".mailbox");
  const binding = {
    args: { ...parent?.args, eventId: "id" },
    ids: { ...parent?.ids, "event-id": "eventId" },
    consumes: { ...parent?.consumes, eventId: { kind: list, from: mailbox ? [list] : [list, view],
      ...(parent && { parents: Object.keys(parent.args) }) } },
  } as const;
  const event = path + "/events/{event-id}";
  return [
    { ...owner, ...parent, op: list, path: path + "/events", operationId: id + ".ListEvents",
      documentation: "user-list-events", fields: summary, produces: produce(list) },
    { ...owner, ...binding, op: prefix + ".event", path: event, operationId: id + ".GetEvents",
      documentation: "event-get", fields: detail, paging: "single" },
    ...(!mailbox ? [{ ...owner, ...parent, ...window, op: view, path: path + "/calendarView",
      operationId: id + ".ListCalendarView", documentation: "calendar-list-calendarview",
      args: { ...parent?.args, ...dates }, produces: produce(list) }] : []),
    { ...owner, ...binding, ...window, version: id === "me" ? "beta" : owner.version,
      op: prefix + ".instances", path: event + "/instances", operationId: id + ".events.ListInstances",
      documentation: "event-list-instances", args: { ...binding.args, ...dates },
      matchArgs: { seriesMasterId: "eventId" }, produces: produce(prefix + ".instances") },
    { ...owner, ...binding, ...files, version: id === "me" ? "beta" : "v1.0",
      op: prefix + ".attachments", path: event + "/attachments", operationId: id + ".events.ListAttachments",
      // The stable default route takes references from the stable, default-only view.
      ...(id === "users.calendar" && { consumes: { eventId: { kind: "calendar.self.view", from: ["calendar.self.view"] } } }) },
  ] as const;
});

const specs = [...owners, ...events];
export function selfCalendarSpecs() { return structuredClone(specs); }

export function validateSelfCalendar(spec: ReadSpec) {
  const reserved = /^calendar\.(?:self|mailbox)\./;
  if (!("ownCalendar" in spec) && !reserved.test(spec.op) && !reserved.test(spec.produces?.kind ?? "") &&
      !Object.values(spec.consumes ?? {}).some(rule => reserved.test(rule.kind))) return;
  const { label: _label, description: _description, terms: _terms, example: _example, ...wire } = spec;
  const expected = specs.find(s => s.op === spec.op);
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
    !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid signed-in calendar contract");
  }
}
