import assert from "node:assert/strict";
import type { Evidence } from "./families.ts";

// No runtime /users selector. Each delegated route is explicitly limited to
// the signed-in user by the same page that documents the /me request.
const base = "/settings/workHoursAndLocations";
export const workPlans = ([
  ["visibility", "get", "me.settings.GetWorkHoursAndLocations", "users.settings.GetWorkHoursAndLocations", "", "MailboxSettings.Read"],
  ["recurrences", "list-recurrences", "me.settings.workHoursAndLocations.ListRecurrences",
    "users.settings.workHoursAndLocations.ListRecurrences", "/recurrences", "Calendars.Read"],
  ["occurrences", "occurrencesview", "me.settings.workHoursAndLocations.occurrencesView",
    "users.user.settings.workHoursAndLocations.occurrencesView",
    "/occurrencesView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')", "Calendars.Read"],
] as const).map(([id, slug, own, user, suffix, scope]) => ({
  authority: "calendar.work." + id, slug: "workhoursandlocationssetting-" + slug, own, user,
  path: "/me" + base + suffix, alias: "/users/{user-id}" + base + suffix, scope,
}));

export function selfEvidence(version: string, page: (slug: string) => string, evidence: Evidence) {
  const rows = new Map(evidence.sources.map(s => [s.id, s]));
  return workPlans.map(({ slug, own, user, path, alias, scope }) => {
    const pageId = version + ":api/" + slug + ".md";
    const first = rows.get(version + ":" + own);
    const second = rows.get(version + ":" + user);
    const lines = page(slug).split(/\r?\n/);
    assert(lines.includes("When using delegated permissions with the `/users/{id}` endpoint, the ID must be the signed-in user's ID.") &&
      lines.includes("GET " + path) && lines.includes("GET " + alias.replace("{user-id}", "{id | userPrincipalName}")),
    "missing signed-in-only evidence on " + pageId);
    assert(first?.kind === "operation" && second?.kind === "operation" && first.path === path && second.path === alias &&
      scope && evidence.pageScopes.get(pageId)?.includes(scope) && [first, second].every(s => s.method === "GET" &&
        s.topic === "Calendar" && s.version === version && !s.body && s.scopes.includes(scope) && s.documentation.includes(slug)),
    "unverified own work settings");
    assert.deepEqual(second.parameters, ["user-id", ...first.parameters]);
    const schema = evidence.groupSchemas?.get(first.id);
    assert(schema && schema === evidence.groupSchemas?.get(second.id), "different work setting response " + pageId);
    return { pageId, sourceId: second.id, anchorId: first.id, key: pageId + "#self:" + second.id, scope };
  });
}
