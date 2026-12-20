import assert from "node:assert/strict";
import { sharedCalendarReads, pendingSharedCalendarReads } from "../../../packages/graph/src/reads/calendar-shared.ts";
import { unsupportedGroupEvents } from "../provenance-calendar.ts";
import { availabilityReads } from "../../../packages/graph/src/reads/calendar-availability.ts";
import { groupCalendarReads } from "../../../packages/graph/src/reads/calendar-group.ts";
import { selfCalendarReads } from "../../../packages/graph/src/reads/calendar-self.ts";
import { calendarDeltaReads } from "../../../packages/graph/src/reads/calendar-delta.ts";
import { reads, reminderView } from "../../../packages/graph/src/reads/calendar.ts";
import { changes, reminderChanges } from "../../../packages/graph/src/changes/calendar.ts";
import type { Resolution, SiblingProof } from "../resolution.ts";
import type { Area, Evidence, Family, Source } from "../families.ts";

// Pattern normalization groups review tasks only. It never supplies a transport or scope.
function shape(row: Source) {
  return row.path?.replace(/\{[^{}/]*\}/g, "{}").replace(/\/$/, "");
}

function task(target: string, task: string, effect = "read", reason?: string): Family {
  return reason ? { target, task, effect, status: "review", reason } : { target, task, effect };
}

function collection(key: string, target: string, noun: string, plural = noun + "s", edits = "POST PATCH DELETE") {
  if (key === "GET") return task(target, "list " + plural);
  if (key === "GET/{}") return task(target, "get " + noun);
  if (key === "GET/$count") return task(target, "count " + plural);
  const allowed = edits.split(" ");
  if (allowed.includes("POST") && key === "POST") return task(target, "create " + noun, "create");
  if (allowed.includes("DELETE") && key === "DELETE/{}") return task(target, "delete " + noun, "delete");
  if (allowed.includes("PATCH") && key === "PATCH/{}") return task(target, "update " + noun, "update");
  if (allowed.includes("PUT") && key === "PUT/{}") return task(target, "replace " + noun, "replace");
}

function events(key: string, target: string) {
  switch (key) {
    case "GET/events": return task(target, "list events");
    case "GET/events/$count": return task(target, "count events");
    case "GET/events/{}": return task(target, "get event");
    case "GET/events/{}/instances": return task(target, "list series instances and exceptions");
    case "GET/events/{}/instances/delta()": return task(target, "track series instance changes");
    case "GET/events/{}/calendar": return task(target, "get containing calendar");
    case "GET/events/delta":
    case "GET/events/delta()": return task(target, "track event changes");
    case "GET/calendarView": return task(target, "view events in a time range");
    case "GET/calendarView/delta":
    case "GET/calendarView/delta()": return task(target, "track calendar view changes");
    case "POST/events": return task(target, "create event", "create and potentially invite");
    case "PATCH/events/{}": return task(target, "edit event", "update and potentially notify");
    case "DELETE/events/{}": return task(target, "delete event", "delete and potentially notify");
    case "POST/calendarView/{}/permanentDelete": return task(target, "purge calendar view event", "permanent delete");
    case "POST/events/{}/permanentDelete": return task(target, "purge event", "permanent delete");
    case "POST/events/{}/cancel": return task(target, "cancel meeting", "cancel and notify");
    case "POST/events/{}/forward": return task(target, "forward invitation", "send and notify");
    case "POST/events/{}/accept": return task(target, "accept invitation", "respond and potentially notify");
    case "POST/events/{}/tentativelyAccept": return task(target, "tentatively accept invitation", "respond and potentially notify");
    case "POST/events/{}/decline": return task(target, "decline invitation", "respond and potentially notify");
    case "POST/events/{}/dismissReminder": return task(target, "dismiss event reminder", "update");
    case "POST/events/{}/snoozeReminder": return task(target, "snooze event reminder", "update");
    case "GET/events/{}/attachments/{}/$value": return task(target, "download event attachment content");
    case "POST/events/{}/attachments/createUploadSession": return task(target, "start event attachment upload", "create upload session");
  }
  if (/^[A-Z]+\/events\/\{\}\/attachments(?:\/|$)/.test(key))
    return collection(key.replace("/events/{}/attachments", ""), target, "event attachment", undefined, "POST DELETE");
  if (/^[A-Z]+\/events\/\{\}\/extensions(?:\/|$)/.test(key))
    return collection(key.replace("/events/{}/extensions", ""), target, "event extension");
}

// resources/event.md defines id as the unique case-sensitive identifier.
// These two APIs explicitly document both forms for a given event ID. Limit
// this equivalence to the reviewed default-calendar issuer and GET projection.
const defaultChildren = [
  { operation: "ListInstances", suffix: "instances", page: "event-list-instances", scope: "Calendars.ReadBasic" },
  { operation: "ListAttachments", suffix: "attachments", page: "event-list-attachments", scope: "Calendars.Read" },
] as const;
function boundDefaultChild(row: Source) {
  if (row.kind !== "operation" || row.version !== "v1.0" || row.method !== "GET" || row.selector !== "me" || row.body) return;
  return defaultChildren.some(({ operation, suffix, page, scope }) =>
    row.operationId === "me.events." + operation && row.id === "v1.0:" + row.operationId &&
    row.path === "/me/events/{event-id}/" + suffix && row.grouped.includes("/me/calendar/events/{event-id}/" + suffix) &&
    row.documentation.includes(page) && row.scopes.includes(scope) &&
    ["event-id", "$select", "#/components/parameters/top", ...(suffix === "instances" ? ["startDateTime", "endDateTime"] : [])]
      .every(key => row.parameters.includes(key)));
}

function mailbox(row: Source) {
  const match = /^\/(me|users\/\{\}|groups\/\{\})(\/.*)$/.exec(shape(row) ?? "");
  if (!match?.[2] || !row.method) return;
  const owner = match[1] === "me" ? "signed-in mailbox" : match[1] === "users/{}" ? "specified user mailbox" : "group mailbox";
  const route = match[2];
  const key = row.method + route;
  switch (key) {
    case "GET/findRoomLists":
    case "GET/findRoomLists()": return task(owner, "find room lists");
    case "GET/findRooms":
    case "GET/findRooms()": return task(owner, "find rooms");
    case "GET/findRooms(RoomList='{}')": return task(owner, "find rooms in a room list");
    case "POST/findMeetingTimes": return task(owner, "suggest meeting times");
    case "POST/findMeetingLocations": return task(owner, "suggest meeting locations", "unverified",
      "Verify location suggestion behavior and delegated scope before treating the undocumented POST as a read.");
    case "GET/reminderView(StartDateTime='{}',EndDateTime='{}')":
    case "GET/reminderView(startDateTime='{}',endDateTime='{}')":
    case "GET/reminderView(startDateTime={},endDateTime={})": return task(owner, "view reminders in a time range");
    case "GET/calendar": return task(owner, "get default calendar");
    case "PATCH/calendar": return task(owner, "update default calendar", "update");
    case "POST/calendars/permanentDelete": return task(owner, "purge calendar", "permanent delete",
      "The documented collection path omits a calendar selector.");
  }
  if (route.startsWith("/settings/workHoursAndLocations")) {
    const sub = route.slice("/settings/workHoursAndLocations".length);
    if (sub === "" && row.method === "GET") return task(owner, "get working hours and locations");
    if (sub === "" && row.method === "PATCH") return task(owner, "update working hours and locations", "update");
    if (sub === "/occurrences/setCurrentLocation" && row.method === "POST") return task(owner, "set current work location", "publish location");
    if (sub === "/occurrencesView(startDateTime='{}',endDateTime='{}')" && row.method === "GET")
      return task(owner, "view work plan in a time range");
    for (const name of ["occurrences", "recurrences"]) {
      if (sub.startsWith("/" + name))
        return collection(row.method + sub.slice(name.length + 1), owner, "work plan " + name.slice(0, -1), undefined, "POST PUT DELETE");
    }
    return;
  }

  const group = "/calendarGroups/{}";
  if (route.startsWith("/calendarGroups") && !route.startsWith(group + "/calendars"))
    return collection(row.method + route.slice("/calendarGroups".length), owner, "calendar group");
  const grouped = route.startsWith(group + "/calendars");
  const calendars = (grouped ? group : "") + "/calendars";
  if (route.startsWith(calendars) && !route.startsWith(calendars + "/{}/")) {
    const target = grouped ? owner + " calendar group" : owner;
    const sub = route.slice(calendars.length);
    if (row.method === "GET" && (sub === "/delta()" || sub === "/delta")) return task(target, "track calendar changes");
    return collection(row.method + sub, target, "calendar");
  }

  const contexts = [
    [calendars + "/{}", grouped ? "calendar in a calendar group" : "named calendar"],
    ["/calendar", "default calendar"],
    ["/messages/{}/event/calendar", "message event calendar"],
    ["/events/{}/calendar", "event calendar"],
  ] as const;
  for (const [prefix, label] of contexts) {
    if (!route.startsWith(prefix + "/")) continue;
    const target = owner + " " + label;
    const sub = row.method + route.slice(prefix.length);
    switch (sub) {
      case "POST/getSchedule": return task(target, "check schedule availability");
      case "POST/permanentDelete": return task(target, "purge calendar", "permanent delete");
      case "GET/allowedCalendarSharingRoles(User='{}')": return task(target, "check permitted sharing roles");
      case "GET/calendarPermissions": return task(target, "list calendar permissions");
      case "GET/calendarPermissions/$count": return task(target, "count calendar permissions");
      case "GET/calendarPermissions/{}": return task(target, "get calendar permission");
      case "POST/calendarPermissions": return task(target, "grant calendar access", "share and potentially notify");
      case "PATCH/calendarPermissions/{}": return task(target, "change calendar access", "change sharing");
      case "DELETE/calendarPermissions/{}": return task(target, "revoke calendar access", "revoke sharing");
    }
    return events(sub, target);
  }
  return events(key, boundDefaultChild(row) ? owner + " default calendar" : owner);
}

function places(row: Source) {
  const path = shape(row);
  if (!path || !row.method || !/^\/places(\/|$)/.test(path)) return;
  const target = "organization places";
  const sub = path.slice("/places".length).replace("/microsoft.graph.", "/graph.").replace(/^((?:\/\{\})?\/graph\.)roomlist(?=\/|$)/, "$1roomList");
  switch (row.method + sub) {
    case "GET/{}": return row.kind === "documentation" && row.documentation === "place-list"
      ? task(target, "list places by type") : task(target, "get place");
    case "GET/$count": return task(target, "count places");
    case "GET/listOperations":
    case "GET/listOperations()": return task(target, "list place operations");
    case "GET/getOperation(id='{}')": return task(target, "get place operation status");
    case "GET/{}/descendants()":
    case "GET/{}/descendants/{}": return task(target, "list descendant places");
    case "POST": return task(target, "create place", "create");
    case "PATCH": return task(target, "batch update places", "bulk update");
    case "PATCH/{}": return task(target, "update place", "update");
    case "DELETE/{}": return task(target, "delete place", "delete");
    case "POST/{}/graph.building/ingestMapFile": return task(target, "import building map", "bulk import");
    case "GET/{}/graph.building/map": return task(target, "get building map");
    case "PATCH/{}/graph.building/map": return task(target, "edit building map", "update");
    case "DELETE/{}/graph.building/map": return task(target, "delete building map", "delete");
  }
  const map = /^\/\{\}\/graph\.building\/map\/(footprints|levels\/\{\}\/(?:fixtures|sections|units)|levels)(\/.*)?$/.exec(sub);
  if (map?.[1]) {
    const name = map[1].split("/").at(-1);
    if (name) return collection(row.method + (map[2] ?? ""), "building map", name.slice(0, -1));
  }
  const type = "graph\\.(building|desk|floor|room|roomList|section|workspace)";
  const typed = new RegExp("^/" + type + "(/\\$count)?$").exec(sub);
  if (typed?.[1] && row.method === "GET") return task(target, (typed[2] ? "count " : "list ") + typed[1] + "s");
  const location = new RegExp("^/\\{\\}(?:/" + type + ")?(/.*)?$").exec(sub);
  if (!location) return;
  let place = location[1] ?? "place";
  let rest = location[2] ?? "";
  if (!rest && row.method === "GET") return task(target, "get " + place);
  if (place === "roomList") {
    const member = /^\/(rooms|workspaces)(\/.*)?$/.exec(rest);
    if (member?.[1]) {
      const name = member[1].slice(0, -1);
      rest = member[2] ?? "";
      if (!rest.startsWith("/{}/")) return collection(row.method + rest, "room list", name);
      place = "room list " + name;
      rest = rest.slice(3);
    }
  }
  if (rest.startsWith("/children"))
    return collection(row.method + rest.slice("/children".length), place, "child place", "child places", "");
  if (rest.startsWith("/checkIns"))
    return collection(row.method + rest.slice("/checkIns".length), place, "place check-in");
}

export const area: Area = {
  topic: "Calendar",
  rules: [{ id: "mailbox", classify: mailbox }, { id: "places", classify: places }],
};

const transports = new Map([...reads, ...sharedCalendarReads, ...pendingSharedCalendarReads].map(({ transport }) => [transport.version + ":" + transport.operationId, transport]));

function selected(sourceId: string, reason: string): Resolution {
  const transport = transports.get(sourceId);
  assert(transport, "Missing reviewed Calendar read " + sourceId);
  return { ...transport, sourceId, transportId: transport.id, reason, kind: "selected" };
}

function alternate(sourceId: string, reason: string): Resolution {
  const transport = transports.get(sourceId.replace(/^beta:/, "v1.0:"));
  assert(transport && sourceId === "beta:" + transport.operationId);
  return { ...transport, version: "beta", sourceId, transportId: transport.id, reason, kind: "alternate" };
}

// These three work-plan pages explicitly limit the delegated /users ID to
// the signed-in user. Preserve the documented selector in the evidence only.
function ownWorkPlan(version: "v1.0" | "beta", source: string, op: string): Resolution {
  const read = reads.find(r => r.transport.id === "calendar.work." + op)?.transport;
  assert(read && read.path.startsWith("/me/settings/workHoursAndLocations"));
  return { ...read, kind: "alias", version, sourceId: version + ":" + source, target: "users",
    path: read.path.replace("/me/", "/users/{user-id}/"), transportId: read.id,
    reason: "Delegated requests require the signed-in user's ID. The matching /me work plan read fixes that identity and keeps the same fields and scope." };
}

function defaultChildProof({ operation, suffix, page, scope }: typeof defaultChildren[number]): Resolution {
  const read = transports.get("v1.0:me.calendar.events." + operation);
  assert(read && read.method === "GET" && read.path === "/me/calendar/events/{event-id}/" + suffix &&
    read.scope === scope && read.documentation === page && read.paging === "page");
  assert.deepEqual(JSON.parse(read.preconditions).consumes, {
    eventId: { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] },
  });
  return { ...read, kind: "alias", sourceId: "v1.0:me.events." + operation, path: "/me/events/{event-id}/" + suffix,
    transportId: read.id, reason: page + " lists both paths for one unique event ID. Only a protected default calendar event can select this " +
      (suffix === "instances" ? "bounded series window." : "attachment metadata page.") };
}

function action(name: string, familyEffect: string, reason: string): SiblingProof {
  const contract = [...changes, ...reminderChanges].find(c => c.operation.op === "calendar." + name);
  assert(contract);
  const preflights = contract.preflights.map(t => ({
    ...t, transportId: t.id,
    sourceId: t.documentation === "user-reminderview" ? t.operationId : t.version + ":" + t.operationId,
    path: t.documentation === "user-reminderview" ? t.path.replace(/\{[\w-]+\}/g, "{}") : t.path,
    reason: t.operationId === "me.GetCalendar" ? "Verify the default calendar reference, owner, sharing flags and edit permission."
      : t.operationId === "me.GetCalendars" ? "Verify a non-default calendar with creator and edit rights and no shared-copy flag."
      : t.documentation === "user-reminderview" ? "Require one matching due reminder in a complete view and bind its version and time."
      : name.endsWith("Reminder") ? "Confirm a single active event, its times, reminder flag, version and ETag."
      : "Bind the event version, organizer, role, recipient list and occurrence to the approval.",
  }));
  const t = contract.transport;
  return { ...t, sourceId: t.version + ":" + t.operationId, transportId: t.id, kind: "selected", familyEffect, reason, preflights };
}

function calendarActions(named: boolean): Resolution[] {
  const prefix = named ? "named." : "";
  const target = named ? "additional calendar you created" : "default calendar";
  return [
    { ...action(prefix + "appointment", "create and potentially invite", "Create only an appointment without attendees on the verified " + target + "."),
      siblings: [action(prefix + "invite", "create and potentially invite", "Require distinct send authority and approval for every required attendee and repeated meeting.")] },
    { ...action(prefix + "rescheduleAppointment", "update and potentially notify", "Move a single timed item only when it has no attendees."),
      siblings: [action(prefix + "rescheduleMeeting", "update and potentially notify", "Require organizer authority and separate approval of every notified attendee.")] },
    action(prefix + "deleteAppointment", "delete and potentially notify", "Delete one personal appointment after confirming an empty attendee list."),
    action(prefix + "accept", "respond and potentially notify", "Send an acceptance only to the organizer of a verified invitation."),
    action(prefix + "tentativelyAccept", "respond and potentially notify", "Send a tentative response only for a verified attendee."),
    action(prefix + "decline", "respond and potentially notify", "Decline one invitation and notify its organizer."),
    action(prefix + "cancel", "cancel and notify", "Cancel a single meeting or occurrence as organizer and notify all current attendees."),
  ];
}

// Only the literal typed examples carry these proofs. Neither the generic
// place-list template nor the shorter generated casts identify this wire path.
function placesProof(id: string, reason: string): Resolution[] {
  const read = reads.find(r => r.transport.id === "calendar.places." + id)?.transport;
  assert(read && read.operationId === "v1.0:api/place-list.md#GET " + read.path);
  return [
    { ...read, kind: "omission", sourceId: read.operationId, transportId: read.id, reason },
    { ...read, version: "beta", kind: "alternate", sourceId: read.operationId.replace(/^v1\.0:/, "beta:"), transportId: read.id,
      reason: "Same documented cast, Place.Read.All scope, projected fields and page controls. " + reason },
  ];
}

const reminders = reminderView.transport;
const reminderProof = {
  ...reminders, transportId: reminders.id, path: reminders.path.replace(/\{[\w-]+\}/g, "{}"),
};

// calendar-delta and event-delta document unparenthesized requests. The
// generated /delta() functions do not inherit their proofs. A /users route
// binds the signed-in object ID and has its own authority, never a /me alias.
const deltaProofs = calendarDeltaReads.flatMap(({ transport: t }): Resolution[] => {
  const path = t.path.replace(/\{[\w-]+\}/g, "{}");
  const proof = { ...t, transportId: t.id, path };
  const owner = t.target === "users" ? "Fix the selector to the signed-in user’s object ID." : "Use the signed-in mailbox.";
  const reason = t.documentation === "calendar-delta" ? "Track calendar names, colors and removals only."
    : path.endsWith("/calendarView/delta") ? "Track occurrences and exceptions in a fixed 31-day maximum window. A removal need not mean deletion."
    : "Track only event and series times on this exact collection. Do not expand instances.";
  const rows: Resolution[] = [{ ...proof, kind: "omission", sourceId: t.operationId, reason: owner + " " + reason }];
  if (t.version === "v1.0") {
    assert(t.documentation === "calendar-delta" || path.endsWith("/calendarView/delta"));
    rows.push({ ...proof, version: "beta", kind: "alternate", sourceId: t.operationId.replace(/^v1\.0:/, "beta:"),
      reason: "Same documented owner selector, scope, projection, range and opaque token paging. " + reason });
  }
  return rows;
});

// The default /users routes on v1.0 and two /me/events child routes already
// have narrower reviewed bindings. Keep those anchors and their issuers intact.
const selfProofs = selfCalendarReads.flatMap(({ transport: t }): Resolution[] => {
  const owner = t.target === "users" ? "Use the signed-in user’s object ID only." : "Use the signed-in mailbox.";
  if (t.operationId.startsWith("v1.0:api/")) {
    assert(t.id === "calendar.self.eventPermissions" || t.id === "calendar.self.eventPermission");
    const proof = { ...t, transportId: t.id, path: t.path.replace(/\{[\w-]+\}/g, "{}") };
    const reason = "Use only the calendar containing a protected signed-in mailbox event. Keep permission references bound to that event.";
    return [{ ...proof, kind: "omission", sourceId: t.operationId, reason },
      { ...proof, kind: "alternate", version: "beta", sourceId: t.operationId.replace("v1.0:", "beta:"),
        reason: "Same documented owner restriction, path, scope, projection and paging. " + reason }];
  }
  const select: Resolution = { ...t, kind: "selected", sourceId: t.version + ":" + t.operationId, transportId: t.id,
    reason: owner + " " + (t.documentation === "event-list-instances" ? "Match the selected series on every occurrence or exception."
      : t.documentation === "event-list-attachments" ? "List attachment metadata only under a protected event."
      : "Keep the listed parent chain and the exact calendar selector.") };
  if (t.version === "beta" || t.operationId === "me.ListCalendarView" || t.documentation === "event-list-attachments" && t.operationId !== "users.events.ListAttachments") return [select];
  return [select, { ...select, kind: "alternate", version: "beta", sourceId: "beta:" + t.operationId,
    reason: "Same documented selector, delegated scope, fields, issuer chain, page policy and parameter set. " + owner }];
});

const groupProofs = groupCalendarReads.flatMap(({ transport: t }): Resolution[] => {
  const reason = "Require verified direct group membership on both sides of the read and separate delegated group authority. " +
    (t.documentation === "calendar-get" ? "Only return calendar name and color." : "Only disclose events with normal sensitivity.");
  return [{ ...t, kind: "selected", transportId: t.id, sourceId: "v1.0:" + t.operationId, reason },
    { ...t, kind: "alternate", transportId: t.id, sourceId: "beta:" + t.operationId, version: "beta",
      reason: "Same group selector, paging, parameters, scope and projection. " + reason }];
});

export function assertCalendarOperations(input: Evidence) {
  const sources = new Map(input.sources.map(row => [row.id, row]));
  for (const proof of [...selfProofs, ...groupProofs]) {
    assert(proof.kind === "selected" || proof.kind === "alternate" || proof.kind === "omission");
    const row = sources.get(proof.sourceId);
    const page = proof.version + ":api/" + proof.documentation + ".md";
    const specific = input.pageScopes.get(page + "#" + proof.sourceId);
    if (proof.sourceId.startsWith(page + "#")) {
      assert(row?.kind === "documentation" && row.path === proof.path && row.method === "GET" &&
        row.documentation === proof.documentation && row.version === proof.version && row.scopes.includes(proof.scope) &&
        specific?.includes(proof.scope) && !input.unsupported?.has(page) &&
        input.apiRequests?.get(page)?.has("GET " + proof.path), "missing event calendar permission proof");
      continue;
    }
    if (proof.documentation === "user-reminderview") {
      assert(specific?.includes(proof.scope) && row?.kind === "operation" && row.path === proof.path &&
        row.method === "GET" && row.selector === proof.target && row.documentation.includes(proof.documentation) &&
        row.scopes.includes(proof.scope) && !input.unsupported?.has(page), "missing reminder metadata proof");
      continue;
    }
    const matrix = ["calendar-get", "calendar-list-calendarpermissions", "calendarpermission-get"].includes(proof.documentation);
    const scope = matrix ? specific : specific ?? input.pageScopes.get(page);
    assert(row?.kind === "operation" && row.method === "GET" && row.version === proof.version && !row.body &&
      row.id === row.version + ":" + row.operationId && row.path === proof.path && row.selector === proof.target &&
      row.documentation.includes(proof.documentation) &&
      row.scopes.includes(proof.scope) && scope?.includes(proof.scope) && !input.unsupported?.has(page) &&
      (proof.sourceId === "v1.0:me.ListCalendarView" ? specific?.includes(proof.scope) :
        input.apiRequests?.get(page)?.has("GET " + shape(row))), "unverified calendar request " + proof.sourceId);
    const ids = [...proof.path.matchAll(/\{([\w-]+)\}/g)].map(match => match[1]);
    const dates = /\/(?:calendarView|instances)$/.test(proof.path) ? ["startDateTime", "endDateTime"] : [];
    const pageArgs = proof.paging === "page" ?
      [...["top", "skip", "search", "filter", "count"].map(k => "#/components/parameters/" + k), "$orderby"] : [];
    assert.deepEqual(row.parameters, [...ids, ...dates, ...pageArgs, "$select", "$expand"], "calendar parameters " + row.id);
  }
}

const availabilityProofs = availabilityReads.flatMap(({ transport: t }): Resolution[] => {
  const reason = (t.target === "users" ? "Bind to the signed-in user’s object ID. " : "") + (t.documentation === "calendar-getschedule"
    ? "Match all supplied addresses and return half-hour availability only."
    : "Suggest half-hour work slots only when the organizer and every requested attendee are free. No booking or invitation.");
  return [{ ...t, kind: "selected", transportId: t.id, sourceId: "v1.0:" + t.operationId, reason },
    { ...t, kind: "alternate", transportId: t.id, sourceId: "beta:" + t.operationId, version: "beta",
      reason: "Same selector, documented query body, scope, bounds, projection and single response. " + reason }];
});

export function assertAvailabilityEvidence(input: Evidence) {
  const sources = new Map(input.sources.map(row => [row.id, row]));
  for (const proof of availabilityProofs) {
    assert(proof.kind === "selected" || proof.kind === "alternate");
    const row = sources.get(proof.sourceId);
    const page = proof.version + ":api/" + proof.documentation + ".md";
    const schema = input.groupSchemas?.get(proof.sourceId);
    assert(row?.kind === "operation" && row.version === proof.version && row.method === "POST" && row.body &&
      row.id === row.version + ":" + row.operationId && row.path === proof.path && row.selector === proof.target &&
      row.documentation.includes(proof.documentation) && row.scopes.includes(proof.scope) && !input.unsupported?.has(page) &&
      input.pageScopes.get(page)?.includes(proof.scope) && input.apiRequests?.get(page)?.has("POST " + shape(row)) &&
      schema && schema === input.groupSchemas?.get("v1.0:" + row.operationId), "unverified availability POST " + proof.sourceId);
    assert.deepEqual(row.parameters, proof.target === "users" ? ["user-id"] : []);
  }
}

// The signed-in /users delta routes accept identifiers selected through
// /me. Each version must still describe the same unique keys and owner flags.
export function assertCalendarOwnerEvidence(input: Evidence) {
  const properties = [
    ["calendar", "id", "String", "The calendar's unique identifier."],
    ["calendargroup", "id", "String", "The group's unique identifier."],
    ["calendar", "isSharedWithMe", "Boolean", "This property is always `false` for a calendar owner."],
    ["calendar", "canShare", "Boolean", "Only the user who created the calendar can share it."],
    ["calendar", "isDefaultCalendar", "Boolean", "`true` if this is the default calendar where new events are created by default, `false` otherwise."],
  ] as const;
  for (const version of ["v1.0", "beta"]) for (const [resource, name, type, statement] of properties) {
    const page = version + ":resources/" + resource + ".md";
    const rows = input.resourcePages?.get(page)?.split(/\r?\n/).map(line => line.split("|").map(cell => cell.trim()))
      .filter(row => row[1] === name);
    assert(rows?.length === 1 && rows[0]?.[2] === type && rows[0]?.[3]?.includes(statement),
      "review calendar ownership evidence " + page + "#" + name);
  }
}

export function assertEvidence(input: Evidence) {
  assertCalendarOwnerEvidence(input);
  assertAvailabilityEvidence(input);
  assertCalendarOperations(input);
  assertDeltaEvidence(input);
}

export function assertDeltaEvidence(input: Evidence) {
  for (const proof of deltaProofs) {
    assert(proof.kind === "omission" || proof.kind === "alternate");
    const page = proof.version + ":api/" + proof.documentation + ".md";
    const request = "GET " + proof.path;
    assert(proof.sourceId === page + "#" + request && input.apiRequests?.get(page)?.has(request) &&
      input.pageScopes.get(page)?.includes(proof.scope) && !input.unsupported?.has(page),
    "unverified calendar delta request " + proof.sourceId);
  }
}

export const resolutions: readonly Resolution[] = [
  ...unsupportedGroupEvents.map((sourceId): Resolution => ({ kind: "excluded", sourceId, evidence: "event-delta",
    reason: "The beta event-delta comparison explicitly rules out group event collections. Group calendar views have separate support." })),
  ...availabilityProofs,
  ...deltaProofs,
  ...selfProofs,
  ...groupProofs,
  action("dismissReminder", "update", "Dismiss one due reminder for a corroborated event in the default calendar."),
  action("snoozeReminder", "update", "Move one due reminder to an approved future UTC time before the event starts."),
  { ...reminderProof, kind: "omission", sourceId: reminders.operationId,
    reason: "Use the documented quoted UTC time range and project event references, subjects and times only." },
  { ...reminderProof, kind: "alternate", version: "beta", sourceId: reminders.operationId.replace(/^v1\.0:/, "beta:"),
    reason: "Both examples have identical signed-in target, quoted parameters, basic scope, time bounds, projection and page policy." },
  ...placesProof("rooms", "List room names, email addresses, capacities and wheelchair access only."),
  ...placesProof("roomLists", "List room list names and addresses without expanding membership."),
  ...placesProof("workspaces", "List workspace names, email addresses, capacities and wheelchair access only."),
  ownWorkPlan("v1.0", "users.settings.GetWorkHoursAndLocations", "visibility"),
  ownWorkPlan("beta", "users.settings.GetWorkHoursAndLocations", "visibility"),
  ownWorkPlan("v1.0", "users.settings.workHoursAndLocations.ListRecurrences", "recurrences"),
  ownWorkPlan("beta", "users.settings.workHoursAndLocations.ListRecurrences", "recurrences"),
  ownWorkPlan("v1.0", "users.user.settings.workHoursAndLocations.occurrencesView", "occurrences"),
  ownWorkPlan("beta", "users.user.settings.workHoursAndLocations.occurrencesView", "occurrences"),
  ...defaultChildren.map(defaultChildProof),
  ...calendarActions(false),
  ...calendarActions(true),
  selected("v1.0:users.GetCalendar", "Read the directly delegated primary calendar for one verified member. Check its owner and report private item permission separately."),
  selected("v1.0:users.calendar.ListEvents", "Recheck the member and primary calendar on each page. Return only normal-sensitivity summaries and protected event references."),
  selected("v1.0:users.calendar.ListCalendarView", "List normal-sensitivity items on a verified member’s shared primary calendar for at most 31 days. Issue no event references."),
  selected("v1.0:users.calendar.events.ListInstances", "Read normal-sensitivity exceptions and occurrences only for the listed series with the same member, calendar and series ID."),
  selected("v1.0:users.calendar.GetEvents", "Match one listed event under the same member and primary calendar. Recheck sensitivity before returning details."),
  selected("v1.0:me.ListCalendarGroups", "Return group names and protected references in the signed-in mailbox."),
  selected("v1.0:me.GetCalendarGroups", "Check a listed group by ID under the same mailbox."),
  selected("v1.0:me.calendarGroups.ListCalendars", "Issue group-bound references for non-default calendars with creator rights, excluding shared copies."),
  selected("v1.0:me.calendarGroups.GetCalendars", "Check one additional calendar under its listed calendar group."),
  selected("v1.0:me.calendarGroups.calendars.ListEvents", "Bind event summaries and references to both the calendar and its group."),
  selected("v1.0:me.calendarGroups.calendars.GetEvents", "Match the event and both listed parents before returning recurrence details."),
  selected("v1.0:me.calendarGroups.calendars.ListCalendarView", "Bound the range to 31 days under the listed group and its owned calendar."),
  selected("v1.0:me.calendarGroups.calendars.events.ListInstances", "Require the series under both protected parents and an explicit bounded date range."),
  selected("v1.0:me.settings.workHoursAndLocations.occurrencesView", "Return only work hours and location type over a bounded UTC interval."),
  selected("v1.0:me.calendar.events.ListAttachments", "List metadata only under a protected default calendar event."),
  selected("v1.0:me.calendars.events.ListAttachments", "Require both the named calendar and its event to list attachment metadata."),
  selected("v1.0:me.calendarGroups.calendars.events.ListAttachments", "Require the group, owned calendar and event to list attachment metadata."),
  selected("v1.0:me.settings.GetWorkHoursAndLocations", "Read only the maximum work location visibility under mailbox settings authority."),
  selected("v1.0:me.GetCalendar", "Read the name and color of the default user calendar directly."),
  selected("v1.0:me.ListCalendars", "Require creator sharing rights and exclude shared and default entries before issuing references."),
  selected("v1.0:me.GetCalendars", "Verify one named calendar from the creator-only collection against its protected ID."),
  selected("beta:me.calendarGroups.ListCalendars", "Only beta exposes the sharing level and group ID for checking shared copies against the listed group. Require shared access separately."),
  selected("v1.0:me.calendar.ListEvents", "Read default calendar event and series summaries without expanding related resources."),
  selected("v1.0:me.calendars.ListEvents", "Bind the event collection and all returned references to the listed non-default calendar."),
  selected("v1.0:me.calendar.GetEvents", "Read one default event and its recurrence by a reference from the event list or view."),
  selected("v1.0:me.calendars.GetEvents", "Verify the event ID and its calendar parent before reading recurrence and response details."),
  selected("v1.0:me.calendar.ListCalendarView", "Use an explicit time range for expanded default calendar occurrences and exceptions."),
  selected("v1.0:me.calendars.ListCalendarView", "Bind the time range and protected calendar ID for this calendar view."),
  selected("v1.0:me.calendar.events.ListInstances", "Limit instances to a bounded interval under one listed default calendar series."),
  selected("v1.0:me.calendars.events.ListInstances", "Bind both the series and its calendar to the requested interval."),
  selected("v1.0:me.calendar.getSchedule", "Read half-hour availability only, checking every returned schedule against the supplied addresses."),
  selected("v1.0:me.settings.workHoursAndLocations.ListRecurrences", "Read recurring work hours and location types without place identifiers."),
  alternate("beta:me.ListCalendarGroups", "Same user group collection, basic scope, name and protected ID projection with identical page controls."),
  alternate("beta:me.GetCalendarGroups", "Same group ID, basic scope and single name lookup."),
  alternate("beta:me.calendarGroups.GetCalendars", "Same group and owned calendar IDs, basic scope and name and color lookup."),
  alternate("beta:me.calendarGroups.calendars.ListEvents", "Same group, calendar, basic scope, event summaries and page controls."),
  alternate("beta:me.calendarGroups.calendars.GetEvents", "Same three protected references, basic scope and event detail fields."),
  alternate("beta:me.calendarGroups.calendars.ListCalendarView", "Same group, owned calendar, basic scope, bounded range and paged occurrence fields."),
  alternate("beta:me.calendarGroups.calendars.events.ListInstances", "Same three references, basic scope and bounded paged exception summaries."),
  alternate("beta:me.settings.workHoursAndLocations.occurrencesView", "Same function path, UTC bounds, calendar read scope, page controls and location type."),
  alternate("beta:me.settings.GetWorkHoursAndLocations", "Same user setting, mailbox settings scope and single visibility property."),
  alternate("beta:me.GetCalendar", "Same default calendar, basic scope and single name and color projection."),
  alternate("beta:me.ListCalendars", "Same basic scope, creator and non-default flags, name, color and paging. Extra sharing properties are unnecessary here."),
  alternate("beta:me.GetCalendars", "Same named calendar ID, basic scope and single name and color projection."),
  alternate("beta:me.calendar.ListEvents", "Same default collection, basic scope, page controls and event summaries."),
  alternate("beta:me.calendars.ListEvents", "Same creator calendar binding, basic scope, event summaries and paging."),
  alternate("beta:me.calendar.GetEvents", "Same default event binding, basic scope, response and recurrence detail."),
  alternate("beta:me.calendars.GetEvents", "Same pair of calendar and event references, basic scope and recurrence detail."),
  alternate("beta:me.calendar.ListCalendarView", "Same default calendar range, basic scope and paged occurrence summaries."),
  alternate("beta:me.calendars.ListCalendarView", "Same named calendar and range, basic scope and paged occurrence summaries."),
  alternate("beta:me.calendar.events.ListInstances", "Same default series reference and range, basic scope and paged exception fields."),
  alternate("beta:me.calendars.events.ListInstances", "Same calendar and series references, range, basic scope and paged exception fields."),
  alternate("beta:me.calendar.getSchedule", "Same user schedule POST, basic scope, UTC interval, addresses and unpaged slot strings."),
  alternate("beta:me.settings.workHoursAndLocations.ListRecurrences", "Same work plan, calendar read scope, recurrence fields and page controls."),
];
