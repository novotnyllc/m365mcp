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
