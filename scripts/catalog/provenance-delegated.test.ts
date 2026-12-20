import assert from "node:assert/strict";
import test from "node:test";
import { contactDelegation, calendarDelegation } from "./provenance-delegated.ts";
import type { Source } from "./families.ts";

test("a known delegated folder is distinct from shared folder discovery", () => {
  const page = [
    "provided delegated permissions (Contacts.Read.Shared or Contacts.ReadWrite.Shared)",
    "allow you to read or write contacts in a shared or delegated folder",
    "has not shared the contact folder nor has he delegated his mailbox",
    "those GET operations will return an error in Microsoft Graph v1.0",
    ...["", "/contacts", "/contacts/{id}"].map(s =>
      "GET users/{Garth-userId | Garth-userPrincipalName}/contactFolders/{folder-id}" + s),
  ].join("\n");
  const links = contactDelegation(page);
  assert.equal(links.length, 3);
  for (const { source } of links) {
    assert(source.path?.startsWith("/users/{}/contactFolders/{}"));
    assert.deepEqual(source.scopes, ["Contacts.Read.Shared"]);
  }
  for (const change of ["Contacts.Read.Shared", "{folder-id}", "will return an error", "v1.0"]) {
    assert.throws(() => contactDelegation(page.replace(change, "")));
  }
});

test("calendar permissions attach only to the primary calendar of the named owner", () => {
  const slugs = ["calendar-get", "calendar-list-events", "event-get"];
  const ids = ["users.GetCalendar", "users.calendar.ListEvents", "users.calendar.GetEvents"];
  const paths = ["", "/events", "/events/{event-id}"];
  const sources = paths.map((suffix, i): Source => ({ kind: "operation", topic: "Calendar", subgroup: "mailbox",
    version: "v1.0", id: "v1.0:" + ids[i], operationId: ids[i]!, method: "GET", path: "/users/{user-id}/calendar" + suffix,
    selector: "users", documentation: [slugs[i]!], scopes: ["Calendars.Read"], grouped: [], parameters: [], body: false, unusual: false }));
  const pageScopes = new Map(slugs.map(slug => ["v1.0:api/" + slug + ".md", ["Calendars.Read"]]));
  const page = [
    "shared his primary calendar _delegated permissions_ (Calendars.Read.Shared or Calendars.ReadWrite.Shared)",
    "correspond to only the owner's mailbox",
    ...paths.map(p => "GET https://graph.microsoft.com/v1.0/users/{Alex-userId | Alex-userPrincipalName}/calendar" +
      p.replace("{event-id}", "{id}")),
    "hasn't shared nor delegated his primary calendar preceding GET operations return an error",
  ].join("\n");
  const links = calendarDelegation(page, { sources, pageScopes });
  assert.deepEqual(links.map(l => l.page), slugs.map((slug, i) => "v1.0:api/" + slug + ".md#v1.0:" + ids[i]));
  for (const { source } of links) assert(source.scopes.includes("Calendars.Read.Shared"));
  for (const s of sources) assert(!s.scopes.includes("Calendars.Read.Shared"));
  for (const change of ["Calendars.Read.Shared", "/calendar/events", "return an error", "v1.0"]) {
    assert.throws(() => calendarDelegation(page.replace(change, ""), { sources, pageScopes }));
  }
});
