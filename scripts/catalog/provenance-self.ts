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

export const ownChats = {
  authority: "teams.chatViews", slug: "chat-list", own: "me.ListChats", user: "users.ListChats",
  path: "/me/chats", alias: "/users/{user-id}/chats", scope: "Chat.ReadBasic",
};

export function chatSelfEvidence(version: string, page: string, { sources, pageScopes, groupSchemas }: Evidence) {
  const { own, user, path, alias, scope, slug } = ownChats;
  const pageId = version + ":api/" + slug + ".md";
  const section = [
    "To get the chats of the specified user (who is the signed-in user) in the organization using delegated permission:",
    '<!-- { "blockType": "ignored" } -->', "```http", "GET /me/chats", "GET /users/{user-id | user-principal-name}/chats", "```", "",
    "To get the chats of the specified user (who may not be signed in or is different from the signed-in user) in the organization, using application permission:",
  ].join("\n");
  const first = sources.find(s => s.id === version + ":" + own);
  const second = sources.find(s => s.id === version + ":" + user);
  assert((version === "v1.0" || version === "beta") && page.split(section).length === 2 &&
    pageScopes.get(pageId)?.includes(scope), "review delegated chat selector " + pageId);
  assert(first?.kind === "operation" && second?.kind === "operation" &&
    first.operationId === own && second.operationId === user && first.path === path && second.path === alias &&
    [first, second].every(s => s.method === "GET" && s.version === version && !s.body &&
      s.topic === "Teams" && s.scopes.includes(scope) && s.documentation.includes(slug)), "unverified chat listing");
  assert.deepEqual(second.parameters, ["user-id", ...first.parameters]);
  assert.deepEqual(second.scopes, first.scopes);
  const schema = groupSchemas?.get(first.id);
  assert(schema && schema === groupSchemas?.get(second.id), "different chat response " + pageId);
  return { pageId, sourceId: second.id, anchorId: first.id, key: pageId + "#self:" + second.id, scope };
}

const recent = "/onenote/notebooks/getRecentNotebooks(includePersonalNotebooks={includePersonalNotebooks})";
export const ownRecent = {
  authority: "onenote.me.recent", slug: "notebook-getrecentnotebooks", own: "me.onenote.notebooks.getRecentNotebooks",
  user: "users.user.onenote.notebooks.getRecentNotebooks", path: "/me" + recent, alias: "/users/{user-id}" + recent,
  scope: "Notes.Read.All",
};

export function recentSelfEvidence(version: string, page: string, { sources, pageScopes, groupSchemas }: Evidence) {
  const { own, user, path, alias, scope, slug } = ownRecent;
  const pageId = version + ":api/" + slug + ".md";
  const lines = page.split(/\r?\n/);
  const self = "The `{id | userPrincipalName}` for the user must match the user encoded in the authorization token used to make the request.";
  assert((version === "v1.0" || version === "beta") && lines.includes(self) && lines.includes("GET " + path) &&
    lines.includes("GET " + alias.replace("{user-id}", "{id | userPrincipalName}")) &&
    pageScopes.get(pageId)?.includes(scope), "missing signed-in OneNote selector evidence");
  const a = sources.find(s => s.id === version + ":" + own);
  const b = sources.find(s => s.id === version + ":" + user);
  assert(a?.kind === "operation" && b?.kind === "operation" && a.path === path && b.path === alias &&
    a.operationId === own && b.operationId === user && a.selector === "me" && b.selector === "users" &&
    a.parameters.includes("includePersonalNotebooks") && [a, b].every(s => s.topic === "OneNote" &&
      s.method === "GET" && !s.body && s.version === version && s.scopes.includes(scope) && s.documentation.includes(slug)));
  assert.deepEqual(b.parameters, ["user-id", ...a.parameters]);
  assert.deepEqual(b.scopes, a.scopes);
  assert(groupSchemas?.get(a.id) && groupSchemas.get(a.id) === groupSchemas.get(b.id), "different recent notebook responses");
  return { pageId, sourceId: b.id, anchorId: a.id, key: pageId + "#self:" + b.id, scope };
}
