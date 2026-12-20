import assert from "node:assert/strict";
import test from "node:test";
import { calendarViewEvidence } from "./provenance-calendar.ts";

test("the interactive mailbox view example proves exactly its stable URL with two required time bounds", () => {
  const sample = `provide the following required query parameters
| startDateTime | String | ISO 8601 format |
| endDateTime   | String | ISO 8601 format |
collection of [event](../resources/event.md) objects
# [HTTP](#tab/http)
<!-- {
  "blockType": "request",
  "name": "user_get_calendarview_e1"
}-->
\`\`\`msgraph-interactive
GET https://graph.microsoft.com/v1.0/me/calendarView?startDateTime=2020-01-01T19:00:00-08:00&endDateTime=2020-01-02T19:00:00-08:00
\`\`\``;
  const source = { id: "v1.0:me.ListCalendarView", kind: "operation", topic: "Calendar", subgroup: "calendar",
    operationId: "me.ListCalendarView", method: "GET", version: "v1.0", selector: "me", unusual: false,
    path: "/me/calendarView", documentation: [], scopes: [], grouped: [], parameters: [], body: false } as const;
  const page = "v1.0:api/user-list-calendarview.md";
  const url = "https://learn.microsoft.com/graph/api/user-list-calendarview?view=graph-rest-1.0";
  const input = { sources: [source], operationEvidence: new Map([[source.id, { url }]]), pageScopes: new Map([[page, ["Calendars.ReadBasic"]]]) };
  const link = calendarViewEvidence(sample, input);
  assert.equal(link.page, page + "#" + source.id);
  assert.deepEqual(link.source.scopes, ["Calendars.ReadBasic"]);
  for (const bad of [sample.replace("v1.0", "beta"), sample.replace("/me/", "/users/{id}/"), sample.replace("endDateTime=", "startDateTime="),
    sample.replace("required", "optional"), sample.replace("collection of [event]", "collection of [calendar]"), sample + sample]) {
    assert.throws(() => calendarViewEvidence(bad, input));
  }
  assert.throws(() => calendarViewEvidence(sample, { ...input, operationEvidence: new Map() }));
  assert.throws(() => calendarViewEvidence(sample, { ...input, pageScopes: new Map([[page, ["Calendars.Read.Shared"]]]) }));
  assert.throws(() => calendarViewEvidence(sample, { ...input, sources: [{ ...source, path: "/me/calendar/calendarView" }] }));
});
