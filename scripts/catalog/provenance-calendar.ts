import assert from "node:assert/strict";
import type { Evidence } from "./families.ts";

// The unqualified /me/calendarView URL appears in an absolute interactive
// request. Both pages show v1.0, so the example supports only the stable URL.
export function calendarViewEvidence(page: string, input: Evidence) {
  const key = "v1.0:api/user-list-calendarview.md";
  const route = "v1.0:me.ListCalendarView";
  const row = input.sources.find(r => r.id === route);
  const sample = ['# [HTTP](#tab/http)', '<!-- {', '  "blockType": "request",', '  "name": "user_get_calendarview_e1"',
    '}-->', '```msgraph-interactive', 'GET https://graph.microsoft.com/v1.0/me/calendarView?' +
    'startDateTime=2020-01-01T19:00:00-08:00&endDateTime=2020-01-02T19:00:00-08:00', '```'].join("\n");
  assert(row?.kind === "operation" && row.method === "GET" && row.path === "/me/calendarView" &&
    row.topic === "Calendar" && row.selector === "me" && row.version === "v1.0" && row.operationId === "me.ListCalendarView" &&
    !row.body && !row.scopes.length && !row.documentation.length && input.operationEvidence?.get(route)?.url ===
      "https://learn.microsoft.com/graph/api/user-list-calendarview?view=graph-rest-1.0" &&
    input.pageScopes.get(key)?.includes("Calendars.ReadBasic") && !input.unsupported?.has(key) &&
    page.split(sample).length === 2 && page.includes("provide the following required query parameters") &&
    ["startDateTime", "endDateTime"].every(k => page.split("\n").some(line =>
      line.startsWith("| " + k + " ") && line.includes("| String |") && line.includes("ISO 8601 format"))) &&
    page.includes("collection of [event](../resources/event.md) objects"), "unverified /me/calendarView example");
  const scopes = ["Calendars.ReadBasic"];
  return { page: key + "#" + route, scopes, source: { ...row, scopes, documentation: ["user-list-calendarview"] } };
}

// This restriction concerns the event collection. The comparison explicitly
// permits change tracking on a group calendarView. Never extend it to views,
// series instances, user calendars or an unreviewed release.
const groupDelta = [
  { operation: "groups.group.events.delta", root: "/events" },
  { operation: "groups.group.calendar.events.delta", root: "/calendar/events" },
];
export const unsupportedGroupEvents = groupDelta.flatMap(({ operation, root }) => [
  "beta:" + operation, "beta:api/event-delta.md#GET /groups/{}" + root + "/delta",
]);

export function groupDeltaEvidence(page: string, input: Evidence) {
  const key = "beta:api/event-delta.md";
  const table = "| Applies to events in user calendars but not group calendars. | Applies to events in user and group calendars. |";
  const hidden = page.split("<!-- Add back and fix html when group calendars are supported")[1]?.split("-->")[0];
  assert(input.pageScopes.has(key) && hidden && page.split(table).length === 2 &&
    page.indexOf("| Delta function on events  | Delta function on calendarView  |") >= 0,
  "review group event delta support");
  return groupDelta.map(({ operation, root }) => {
    const request = "GET /groups/{}" + root + "/delta";
    const line = "GET /groups/{id}" + root + "/delta";
    const doc = input.sources.find(s => s.id === key + "#" + request);
    const row = input.sources.find(s => s.id === "beta:" + operation);
    assert(hidden.split("\n").some(s => s.trim() === line) && page.split("\n").filter(s => s.trim() === line).length === 1 &&
      doc?.kind === "documentation" && doc.topic === "Calendar" && doc.method === "GET" && doc.version === "beta" &&
      doc.documentation === "event-delta" && doc.request === request && doc.path === request.slice(4) &&
      row?.kind === "operation" && row.version === "beta" && row.topic === "Calendar" && row.selector === "groups" &&
      row.method === "GET" && row.path === "/groups/{group-id}" + root + "/delta()" && row.operationId === operation &&
      !row.body && !row.documentation.length && !row.scopes.length && input.operationEvidence?.get(row.id)?.url ===
      "https://learn.microsoft.com/graph/api/event-delta?view=graph-rest-beta", "review exact group event delta selectors");
    return { page: key + "#" + row.id, scopes: [] as string[], source: { ...row, documentation: ["event-delta"], scopes: [] as string[] } };
  });
}

// The metadata declares PascalCase parameter names. Preserve those exact
// named strings, independently from the lower-case interactive example.
// The response digest covers [no request body, reminderViewResponse, 4XX,
// 5XX]. The immutable metadata pin also covers the referenced reminder model.
export function reminderOperationEvidence(version: string, input: Evidence) {
  const slug = "user-reminderview";
  const key = version + ":api/" + slug + ".md";
  const scope = "Calendars.ReadBasic";
  const request = "GET /users/{}/reminderView(startDateTime={},endDateTime={})";
  const url = "https://learn.microsoft.com/graph/api/user-reminderview?view=graph-rest-" + (version === "beta" ? "beta" : "1.0");
  assert((version === "v1.0" || version === "beta") && input.pageScopes.get(key)?.includes(scope) &&
    input.apiRequests?.get(key)?.has(request) && !input.unsupported?.has(key), "review reminder operation page");
  return ["me", "users"].map(selector => {
    const own = selector === "users";
    const operationId = own ? "users.user.reminderView" : "me.reminderView";
    const id = version + ":" + operationId;
    const path = (own ? "/users/{user-id}" : "/me") + "/reminderView(StartDateTime='{StartDateTime}',EndDateTime='{EndDateTime}')";
    const row = input.sources.find(s => s.id === id);
    assert(row?.kind === "operation" && row.topic === "Calendar" && row.version === version && row.method === "GET" &&
      row.path === path && row.operationId === operationId && row.selector === selector && !row.body &&
      !row.documentation.length && !row.scopes.length && input.operationEvidence?.get(id)?.url === url &&
      input.groupSchemas?.get(id) === "44896ba5314cc45c9ff2edc21441d2a2991f018df764efa082cef1bb03c7bcd5",
    "review named reminder parameters and response " + id);
    assert.deepEqual(row.parameters, [...(own ? ["user-id"] : []), "StartDateTime", "EndDateTime",
      ...["top", "skip", "search", "filter", "count"].map(name => "#/components/parameters/" + name)]);
    const scopes = [scope];
    return { page: key + "#" + id, scopes, source: { ...row, scopes, documentation: [slug] } };
  });
}

// Delegated authority varies by row on these pages. The calendarPermission
// resource explicitly limits reads to the owner. Only review the signed-in
// user's primary calendar or the one containing a selected user event.
export function ownerPermissions(version: string, resource: string, api: (slug: string) => string, input: Evidence) {
  assert((version === "v1.0" || version === "beta") &&
    resource.includes("List, create, get, update, and delete of calendar permissions is supported on behalf of only the calendar owner."),
  "review permission ownership");
  return ["calendar-list-calendarpermissions", "calendarpermission-get"].flatMap(slug => {
    const page = api(slug);
    const key = version + ":api/" + slug + ".md";
    const listed = slug === "calendar-list-calendarpermissions";
    const operationId = "users.calendar." + (listed ? "List" : "Get") + "CalendarPermissions";
    const path = "/users/{user-id}/calendar/calendarPermissions" + (listed ? "" : "/{calendarPermission-id}");
    const row = input.sources.find(r => r.id === version + ":" + operationId);
    const matrix = page.split("\n").filter(s => s.startsWith("|")).map(s => s.split("|").map(c => c.trim()));
    const headers = matrix.filter(r => r[1] === "Calendar");
    const user = matrix.filter(r => r[1] === "user calendar");
    assert(headers.length === 1 && headers[0]?.[2] === "Delegated (work or school account)" && user.length === 1 &&
      user[0]?.[2] === "Calendars.ReadBasic, Calendars.Read, Calendars.ReadWrite" && input.pageScopes.get(key)?.length === 0 &&
      page.split("\n").includes("GET " + path.replace(/\{[\w-]+\}/g, "{id}")) &&
      row?.kind === "operation" && row.topic === "Calendar" && row.method === "GET" && row.path === path &&
      row.selector === "users" && !row.body && !row.scopes.length && row.documentation.length === 1 && row.documentation[0] === slug,
    "invalid delegated calendar permission selector " + key);
    const viaEvent = "/users/{}/events/{}/calendar/calendarPermissions" + (listed ? "" : "/{}");
    const doc = input.sources.find(r => r.id === key + "#GET " + viaEvent);
    assert(page.split("\n").includes("GET " + viaEvent.replaceAll("{}", "{id}")) &&
      doc?.kind === "documentation" && doc.topic === "Calendar" && doc.method === "GET" && doc.path === viaEvent &&
      doc.documentation === slug && doc.version === version && !doc.scopes.length, "review event calendar permission selector " + key);
    const scopes = ["Calendars.ReadBasic"];
    return [row, doc].map(entry => ({ page: key + "#" + entry.id, scopes, source: { ...entry, scopes } }));
  });
}
