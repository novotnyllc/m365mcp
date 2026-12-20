import assert from "node:assert/strict";
import test from "node:test";
import { calendarViewEvidence, groupDeltaEvidence, unsupportedGroupEvents, ownerPermissions, reminderOperationEvidence } from "./provenance-calendar.ts";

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

test("only the two explicitly unsupported group event collections get a scope-free exclusion link", () => {
  const page = `| Delta function on events  | Delta function on calendarView  |
| Applies to events in user calendars but not group calendars. | Applies to events in user and group calendars. |
<!-- Add back and fix html when group calendars are supported
GET /groups/{id}/events/delta
GET /groups/{id}/calendar/events/delta
-->`;
  const key = "beta:api/event-delta.md";
  const sources = ["", "/calendar"].flatMap(segment => {
    const operationId = segment ? "groups.group.calendar.events.delta" : "groups.group.events.delta";
    const path = "/groups/{}" + segment + "/events/delta";
    const request = "GET " + path;
    const common = { topic: "Calendar", version: "beta", method: "GET", scopes: [], subgroup: "calendar" } as const;
    return [
      { ...common, id: "beta:" + operationId, kind: "operation", path: path.replace("{}", "{group-id}") + "()",
        operationId, documentation: [], selector: "groups", grouped: [], unusual: true, parameters: [], body: false },
      { ...common, id: key + "#" + request, kind: "documentation", path, documentation: "event-delta", request },
    ] as const;
  });
  const url = "https://learn.microsoft.com/graph/api/event-delta?view=graph-rest-beta";
  const input = { sources, operationEvidence: new Map(sources.map(row => [row.id, { url }])), pageScopes: new Map([[key, ["Calendars.ReadBasic"]]]) };
  assert.deepEqual(sources.map(s => s.id), unsupportedGroupEvents);
  const links = groupDeltaEvidence(page, input);
  assert.equal(links.length, 2);
  for (const link of links) {
    assert.deepEqual(link.scopes, []);
    assert.deepEqual(link.source.scopes, []);
    assert.deepEqual(link.source.documentation, ["event-delta"]);
  }
  for (const patch of [page.replace("but not", "and"), page.replace("<!--", ""), page.replace("events/delta", "calendarView/delta"),
    page + "\nGET /groups/{id}/events/delta"]) assert.throws(() => groupDeltaEvidence(patch, input));
  assert.throws(() => groupDeltaEvidence(page, { ...input, operationEvidence: new Map() }));
  for (const path of ["/me/events/delta()", "/groups/{group-id}/calendarView/delta()", "/groups/{group-id}/events/{event-id}/instances/delta()"]) {
    assert.throws(() => groupDeltaEvidence(page, { ...input, sources: sources.map(s => ({ ...s, path })) }));
  }
});

test("generated reminder reads require exact parameter casing, response, page scope and same-version pointer", () => {
  for (const version of ["v1.0", "beta"]) {
    const key = version + ":api/user-reminderview.md";
    const sources = ["me", "users"].map(selector => {
      const own = selector === "users";
      const operationId = own ? "users.user.reminderView" : "me.reminderView";
      const path = (own ? "/users/{user-id}" : "/me") + "/reminderView(StartDateTime='{StartDateTime}',EndDateTime='{EndDateTime}')";
      const parameters = [...(own ? ["user-id"] : []), "StartDateTime", "EndDateTime",
        ...["top", "skip", "search", "filter", "count"].map(name => "#/components/parameters/" + name)];
      return { version, id: version + ":" + operationId, operationId, kind: "operation", method: "GET", path, selector, parameters,
        topic: "Calendar", subgroup: "reminderView", scopes: [], documentation: [], body: false, unusual: true, grouped: [] } as const;
    });
    const url = "https://learn.microsoft.com/graph/api/user-reminderview?view=graph-rest-" + (version === "beta" ? "beta" : "1.0");
    const input = { sources, pageScopes: new Map([[key, ["Calendars.ReadBasic"]]]),
      apiRequests: new Map([[key, new Set(["GET /users/{}/reminderView(startDateTime={},endDateTime={})"])]]),
      operationEvidence: new Map(sources.map(row => [row.id, { url }])),
      groupSchemas: new Map(sources.map(row => [row.id, "44896ba5314cc45c9ff2edc21441d2a2991f018df764efa082cef1bb03c7bcd5"])) };
    assert.equal(reminderOperationEvidence(version, input).length, 2);
    for (const patch of [{ pageScopes: new Map() }, { operationEvidence: new Map() }, { groupSchemas: new Map() },
      { apiRequests: new Map() }, { sources: sources.map(s => ({ ...s, parameters: s.parameters.slice(1) })) },
      { sources: sources.map(s => ({ ...s, path: s.path.replace("EndDateTime", "endDateTime") })) }]) {
      assert.throws(() => reminderOperationEvidence(version, { ...input, ...patch }));
    }
  }
});

test("an owner-only sharing matrix never transfers a group or delegate grant", () => {
  for (const version of ["v1.0", "beta"]) {
    const resource = "List, create, get, update, and delete of calendar permissions is supported on behalf of only the calendar owner.";
    const api = (slug: string) => `| Calendar | Delegated (work or school account) | Application |
| user calendar | Calendars.ReadBasic, Calendars.Read, Calendars.ReadWrite | Calendars.Read |
| group calendar | Group.Read.All, Group.ReadWrite.All | Not supported. |
GET /users/{id}/events/{id}/calendar/calendarPermissions${slug === "calendarpermission-get" ? "/{id}" : ""}
GET /users/{id}/calendar/calendarPermissions${slug === "calendarpermission-get" ? "/{id}" : ""}`;
    const pageScopes = new Map<string, string[]>();
    const sources = ["calendar-list-calendarpermissions", "calendarpermission-get"].map(slug => {
      pageScopes.set(version + ":api/" + slug + ".md", []);
      const item = slug === "calendarpermission-get";
      const operationId = "users.calendar." + (item ? "Get" : "List") + "CalendarPermissions";
      return { id: version + ":" + operationId, version, kind: "operation", topic: "Calendar", subgroup: "calendar",
        operationId, selector: "users", method: "GET", body: false, grouped: [], unusual: false, parameters: [],
        path: "/users/{user-id}/calendar/calendarPermissions" + (item ? "/{calendarPermission-id}" : ""), documentation: [slug], scopes: [] } as const;
    });
    const viaEvent = sources.map(s => {
      const path = "/users/{}/events/{}/calendar/calendarPermissions" + (s.operationId.includes("Get") ? "/{}" : "");
      const request = "GET " + path;
      const documentation = s.documentation[0];
      return { ...s, id: version + ":api/" + documentation + ".md#" + request, request, path, documentation, kind: "documentation" } as const;
    });
    const input = { sources: [...sources, ...viaEvent], pageScopes };
    const links = ownerPermissions(version, resource, api, input);
    assert.equal(links.length, 4);
    for (const link of links) assert.deepEqual(link.scopes, ["Calendars.ReadBasic"]);
    assert.throws(() => ownerPermissions(version, resource, api, { ...input, sources }));
    assert.throws(() => ownerPermissions(version, "", api, input));
    for (const from of ["Calendars.ReadBasic", "Delegated (work or school account)", "GET /users/", "user calendar"]) {
      assert.throws(() => ownerPermissions(version, resource, slug => api(slug).replace(from, "group calendar"), input));
    }
    assert.throws(() => ownerPermissions(version, resource, api,
      { ...input, sources: sources.map(s => ({ ...s, path: s.path.replace("users", "groups") })) }));
  }
});
