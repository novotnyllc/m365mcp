import assert from "node:assert/strict";
import { documentationSource, type Evidence } from "./families.ts";

export const sharedContacts = "outlook-get-shared-contacts-folders";
export const sharedCalendar = "outlook-get-shared-events-calendars";

function once(lines: string[], request: string) {
  assert.equal(lines.filter(line => line === request).length, 1, "missing or duplicate shared example " + request);
}

// The owner is fixed by a separate member proof. Only a known shared folder
// can be addressed. These examples never grant folder discovery.
export function contactDelegation(page: string) {
  const key = "v1.0:concepts/" + sharedContacts + ".md";
  const lines = page.split("\n");
  assert(page.includes("provided delegated permissions (Contacts.Read.Shared or Contacts.ReadWrite.Shared)") &&
    page.includes("allow you to read or write contacts in a shared or delegated folder") &&
    page.includes("has not shared the contact folder") && page.includes("nor has he delegated his mailbox") &&
    page.includes("those GET operations will return an error") && page.includes("in Microsoft Graph v1.0"),
  "review contact folder delegation");
  return ["", "/contacts", "/contacts/{id}"].map(suffix => {
    once(lines, "GET users/{Garth-userId | Garth-userPrincipalName}/contactFolders/{folder-id}" + suffix);
    const request = "GET /users/{}/contactFolders/{}" + suffix.replace("{id}", "{}");
    const source = documentationSource("v1.0", sharedContacts, ["Contacts.Read.Shared"],
      { topic: "People", subgroup: "Shared contacts", request });
    return { page: key, source: { ...source, id: key + "#" + request } };
  });
}

// Supplement a single page-and-source permission slot. Neither the shared
// recipient's copy nor a named calendar is the owner's primary calendar.
export function calendarDelegation(page: string, { sources, pageScopes }: Evidence) {
  const concept = "v1.0:concepts/" + sharedCalendar + ".md";
  const primary = page.split("## Share recipient: Get shared, custom calendar")[0] ?? "";
  const lines = primary.split("\n");
  const scope = "Calendars.Read.Shared";
  assert(primary.includes("shared his primary calendar") &&
    primary.includes("_delegated permissions_ (Calendars.Read.Shared or Calendars.ReadWrite.Shared)") &&
    primary.includes("correspond to only the owner's mailbox") && primary.includes("hasn't shared nor delegated his primary calendar") &&
    primary.includes("preceding GET operations return an error"), "review primary calendar delegation");
  return ([
    ["users.GetCalendar", "calendar-get", ""],
    ["users.calendar.ListEvents", "calendar-list-events", "/events"],
    ["users.calendar.GetEvents", "event-get", "/events/{event-id}"],
  ] as const).map(([id, slug, suffix]) => {
    once(lines, "GET https://graph.microsoft.com/v1.0/users/{Alex-userId | Alex-userPrincipalName}/calendar" +
      suffix.replace("{event-id}", "{id}"));
    const row = sources.find(s => s.id === "v1.0:" + id);
    assert(row?.kind === "operation" && row.operationId === id && row.topic === "Calendar" && row.version === "v1.0" &&
      row.method === "GET" && row.path === "/users/{user-id}/calendar" + suffix && row.documentation.includes(slug) &&
      !row.scopes.includes(scope), "unexpected shared calendar operation");
    const alias = "v1.0:api/" + slug + ".md";
    const key = alias + "#" + row.id;
    const prior = pageScopes.get(key) ?? pageScopes.get(alias);
    assert(prior && prior.includes("Calendars.Read") && !prior.includes(scope), "missing calendar page permission");
    return { concept, page: key, scopes: [...prior, scope], source: { ...row, scopes: [...row.scopes, scope].sort() } };
  });
}
