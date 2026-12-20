import type { Area, Family, Source } from "../families.ts";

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
  return events(key, owner);
}

function places(row: Source) {
  const path = shape(row);
  if (!path || !row.method || !/^\/places(\/|$)/.test(path)) return;
  const target = "organization places";
  const sub = path.slice("/places".length).replace("/microsoft.graph.", "/graph.").replace("/graph.roomlist/", "/graph.roomList/");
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
