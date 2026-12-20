import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource } from "./families.ts";
import { area } from "./areas/files.ts";
import { calendarEvidence, reminderEvidence, ownRootEvidence, placeEvidence, messageAttachmentEvidence, sharedInboxEvidence, noteEvidence, resourceEvidence, siteEvidence } from "./provenance-resources.ts";
import type { Source } from "./families.ts";

const root = "/drives/{drive-id}/root/children";
const locations = [
  "/me/drive", "/me/drives", "/drives/{drive-id}", root, "/me/drive/items/{item-id}",
  "/me/drive/special/{special-id}", "/users/{user-id}/drive", "/groups/{group-id}/drive", "/shares/{share-id}",
];
function fixture(version: "v1.0" | "beta") {
  const paths = version === "beta" ? locations : [...locations, "/sites/{site-id}/drive", "/sites/{site-id}/drives"];
  const rows = paths.map(path => "| `" + path + "` | " + (path === root
    ? "Enumerate the **DriveItem** resources in the root of a specific **Drive**." : "Location") + " |");
  const page = ["## Commonly accessed resources", "", "| Path | Resource |", "|---|---|", ...rows].join("\n");
  const children: Source = {
    kind: "operation", id: version + ":drives.items.ListChildren", version, operationId: "drives.items.ListChildren",
    path: "/drives/{drive-id}/items/{driveItem-id}/children", method: "GET", topic: "Files", subgroup: "items",
    documentation: ["driveitem-list-children"], scopes: ["Files.Read", "Files.ReadWrite"], grouped: [],
    parameters: [], body: false, selector: "drives", unusual: false,
  };
  const sources = paths.filter(path => path !== root).map(path => ({ ...children, path, id: version + ":" + path }));
  sources.push(children);
  const pageScopes = new Map([[version + ":api/driveitem-list-children.md", ["Files.Read", "Files.ReadWrite"]]]);
  return { page, sources, pageScopes };
}

test("only the documented specific-drive root gets a separate permission-bound route per version", () => {
  for (const version of ["v1.0", "beta"] as const) {
    const evidence = fixture(version);
    const { page } = evidence;
    const { source, aliases } = resourceEvidence(version, page, evidence);
    assert.equal(aliases.length, version === "beta" ? 9 : 11);
    assert.equal(source.id, version + ":resources/onedrive.md#GET /drives/{}/root/children");
    assert.deepEqual(source.scopes, ["Files.Read"]);
    assert.equal(classify(area, source)?.effect, "read");
    assert.throws(() => resourceEvidence(version, page.replace(root, "/me/drive/root/children"), evidence));
    assert.throws(() => resourceEvidence(version, page.replace("Enumerate", "Remove"), evidence));
    assert.throws(() => resourceEvidence(version, page, { ...evidence, pageScopes: new Map() }));
    assert.throws(() => resourceEvidence(version, page, { ...evidence, sources: evidence.sources.slice(0, -1) }));
    assert.throws(() => resourceEvidence(version, page, { ...evidence, sources: [...evidence.sources, source] }));
  }
});

test("site ID link requires the same operation, selector, documented key and delegated permission", () => {
  const version = "v1.0";
  const row: Source = {
    kind: "operation", version, id: version + ":sites.site.GetSite", operationId: "sites.site.GetSite",
    method: "GET", path: "/sites/{site-id}", topic: "SharePoint", subgroup: "sites", documentation: [],
    scopes: [], grouped: [], parameters: [], body: false, selector: "sites", unusual: false,
  };
  const evidence = { sources: [row], pageScopes: new Map([["v1.0:api/site-get.md", ["Sites.Read.All"]]]) };
  const resource = "| [Get site][] | site | Access a sharePoint site using the siteId.|\n[Get site]: ../api/site-get.md";
  const key = "contoso.sharepoint.com" + ",00000000-0000-0000-0000-000000000000".repeat(2);
  const api = '### Example 1: Get a site using the site ID\n"name": "get-site", "scopes": "sites.read.all", "sampleKeys": ["' +
    key + '"]\nGET https://graph.microsoft.com/v1.0/sites/' + key;
  assert.deepEqual(siteEvidence(version, resource, api, evidence).source.documentation, ["site-get"]);
  assert.deepEqual(row.documentation, []);
  assert.throws(() => siteEvidence(version, resource, api + "/pages", evidence));
  assert.throws(() => siteEvidence(version, resource, api.replace(key, "root"), evidence));
  assert.throws(() => siteEvidence(version, resource.replace("siteId", "path"), api, evidence));
  assert.throws(() => siteEvidence(version, resource, api, { ...evidence, pageScopes: new Map() }));
});

test("calendar matrix never mixes a user's delegated permissions with a group's", () => {
  const page = [
    "| Calendar | Delegated (work or school account) | Application |",
    "| user calendar | Calendars.ReadBasic, Calendars.Read, Calendars.ReadWrite | Other.Read |",
    "| group calendar | Group.Read.All, Group.ReadWrite.All | Other.Read |",
  ].join("\n");
  const user: Source = {
    id: "beta:me.GetCalendar", version: "beta", kind: "operation", operationId: "me.GetCalendar",
    topic: "Calendar", subgroup: "calendar", method: "GET", path: "/me/calendar", documentation: ["calendar-get"],
    grouped: [], selector: "me", parameters: [], body: false, unusual: false, scopes: [],
  };
  const group = { ...user, path: "/groups/{group-id}/calendar", id: "beta:groups.GetCalendar" };
  const evidence = { sources: [user, group], pageScopes: new Map([["beta:api/calendar-get.md", []]]) };
  const [a, b] = calendarEvidence("beta", "calendar-get", page, evidence);
  assert.deepEqual(a?.scopes, ["Calendars.ReadBasic", "Calendars.Read", "Calendars.ReadWrite"]);
  assert.deepEqual(b?.scopes, ["Group.Read.All", "Group.ReadWrite.All"]);
  assert.notEqual(a?.page, b?.page);
  assert.throws(() => calendarEvidence("beta", "calendar-get", page.replace("Delegated", "Other"), evidence));
  assert.throws(() => calendarEvidence("beta", "calendar-get", page.replace("Calendars.ReadBasic", "Group.Read.All"), evidence));
  assert.throws(() => calendarEvidence("beta", "calendar-get", page, { ...evidence, sources: [{ ...user, path: "/me/events" }] }));
});

test("OneNote page content proof rejects a different selector, $value and absent permission", () => {
  const page = "**Getting page content**\nGET /me/onenote/pages/{id}/content[?includeIDs=true]\n## Permissions";
  const source: Source = {
    id: "v1.0:me.onenote.GetPagesContent", version: "v1.0", kind: "operation", operationId: "me.onenote.GetPagesContent",
    method: "GET", path: "/me/onenote/pages/{onenotePage-id}/content", topic: "OneNote", subgroup: "pages",
    scopes: [], documentation: [], selector: "me", parameters: [], grouped: [], unusual: false, body: false,
  };
  const evidence = { sources: [source], pageScopes: new Map([["v1.0:api/page-get.md", ["Notes.Read", "Notes.Read.All"]]]) };
  assert.deepEqual(noteEvidence("v1.0", page, evidence).source.scopes, ["Notes.Read", "Notes.Read.All"]);
  assert.throws(() => noteEvidence("v1.0", page, { ...evidence, pageScopes: new Map([["v1.0:api/page-get.md", ["Notes.Read"]]]) }), /shared/);
  assert.throws(() => noteEvidence("v1.0", page.replace("/me/", "/users/{id}/"), evidence));
  assert.throws(() => noteEvidence("v1.0", page.replace("/content", "/$value"), evidence));
  assert.throws(() => noteEvidence("v1.0", page, { ...evidence, pageScopes: new Map() }));
});

test("message attachment work scope is local to the exact operation and its containing resource", () => {
  const operationId = "me.messages.GetAttachments";
  const row: Source = { kind: "operation", version: "v1.0", id: "v1.0:" + operationId, operationId,
    topic: "Mail", subgroup: "attachments", method: "GET", path: "/me/messages/{message-id}/attachments/{attachment-id}",
    documentation: ["attachment-get"], scopes: [], grouped: [], selector: "me", body: false, unusual: false, parameters: [] };
  const page = [
    "## Permissions", "| Supported resource | Delegated (work or school account) | Delegated (personal Microsoft account) | Application |",
    "| [message](../resources/message.md) | Mail.Read | Mail.Read | Mail.Read |", "## HTTP request",
    "GET /me/messages/{id}/attachments/{id}",
  ].join("\n");
  const check = (text: string, source = row) => messageAttachmentEvidence("v1.0", text, { sources: [source], pageScopes: new Map() });
  assert.equal(check(page).page, "v1.0:api/attachment-get.md#" + row.id);
  assert.deepEqual(check(page).source.scopes, ["Mail.Read"]);
  assert.deepEqual(row.scopes, []);
  assert.throws(() => check(page.replace("Mail.Read", "Not supported")));
  assert.throws(() => check(page.replace("[message]", "[event]")));
  assert.throws(() => check(page.replace("/me/", "/users/{id}/")));
  assert.throws(() => check(page, { ...row, path: row.path + "/$value" }));
  const folder = { ...row, id: "v1.0:me.mailFolders.messages.GetAttachments",
    path: "/me/mailFolders/{mailFolder-id}/messages/{message-id}/attachments/{attachment-id}",
    operationId: "me.mailFolders.messages.GetAttachments" };
  const exact = "GET /me/mailFolders/{id}/messages/{id}/attachments/{id}";
  const nested = (route: string) => messageAttachmentEvidence("v1.0", page + "\n" + route,
    { sources: [row, folder], pageScopes: new Map() }, true);
  assert.equal(nested(exact).page, "v1.0:api/attachment-get.md#" + folder.id);
  assert.deepEqual(nested(exact).source.scopes, ["Mail.Read"]);
  for (const changed of ["", exact + "/$value", exact.replace("/me/", "/users/{id}/"), exact + "\n" + exact]) {
    assert.throws(() => nested(changed));
  }
});

test("delegated mail concept evidence binds three literal Inbox examples and preserves denial", () => {
  const prefix = "GET users/{Garth-userId | Garth-userPrincipalName}/mailfolders('Inbox')";
  const page = [
    "Use the delegated permissions, `Mail.Read.Shared` or `Mail.ReadWrite.Shared`, to respectively read or write messages in a shared or delegated folder.",
    "hasn't shared his Inbox nor has he delegated his mailbox those GET operations return an error in Microsoft Graph v1.0",
    prefix, prefix + "/messages", prefix + "/messages/{id}",
  ].join("\n");
  const rows = sharedInboxEvidence(page).map(link => link.source);
  assert.deepEqual(rows.map(row => row.path), ["", "/messages", "/messages/{}"].map(s => "/users/{}/mailfolders('Inbox')" + s));
  assert(rows.every(row => row.scopes.length === 1 && row.scopes[0] === "Mail.Read.Shared"));
  for (const change of ["Mail.Read.Shared", "those GET operations return an error", "Inbox')/messages", "v1.0"]) {
    assert.throws(() => sharedInboxEvidence(page.replace(change, "unknown")));
  }
  assert.throws(() => sharedInboxEvidence(page + "\n" + prefix));
});

test("place examples bind exact casts, versions and delegated scope without aliasing generated paths", () => {
  const typeNames = ["room", "roomlist", "workspace"];
  const page = "\nGET /places/{placeType}\n" + typeNames.map(type => [
    '  "blockType": "request",', '  "name": "get_all_' + type + 's"', "}-->", "```msgraph-interactive",
    "GET https://graph.microsoft.com/v1.0/places/microsoft.graph." + type, "```",
  ].join("\n")).join("\n");
  const scopes = ["Place.Read.All", "Place.ReadWrite.All"];
  const source = documentationSource("v1.0", "place-list", scopes, { topic: "Calendar", subgroup: "places", request: "GET /places/{}" });
  const evidence = { sources: [source], pageScopes: new Map([["v1.0:api/place-list.md", scopes]]) };
  const links = placeEvidence("v1.0", page, evidence);
  assert.deepEqual(links.map(l => l.source.path), typeNames.map(t => "/places/microsoft.graph." + t));
  for (const link of links) assert.deepEqual(link.source.scopes, ["Place.Read.All"]);
  for (const change of [page.replace("v1.0", "beta"), page.replace("microsoft.", ""), page.replace(".roomlist", ".roomList"),
    page.replace("get_all_rooms", "other"), page + page]) assert.throws(() => placeEvidence("v1.0", change, evidence));
  assert.throws(() => placeEvidence("v1.0", page, { ...evidence, pageScopes: new Map() }));
  assert.throws(() => placeEvidence("v1.0", page, { ...evidence, sources: [source, ...links.map(l => l.source)] }));
});

test("the own-drive root example cannot grant arbitrary drive, path or alternate selectors", () => {
  const page = ['<!-- { "blockType": "request", "name": "get-drive-root", "tags": "service.graph" }-->',
    "", "```msgraph-interactive", "GET /me/drive/root", "```"].join("\n");
  const evidence = { sources: [], pageScopes: new Map([["v1.0:api/driveitem-get.md", ["Files.Read"]]]) };
  const { source } = ownRootEvidence(page, evidence);
  assert.equal(source.id, "v1.0:api/driveitem-get.md#GET /me/drive/root");
  for (const path of ["/me/drive/root:/{path}", "/drives/{}/root", "/me/drive/root/children"]) {
    assert.throws(() => ownRootEvidence(page.replace("/me/drive/root", path), evidence));
  }
  assert.throws(() => ownRootEvidence(page, { ...evidence, sources: [source] }));
  assert.throws(() => ownRootEvidence(page, { ...evidence, pageScopes: new Map([["beta:api/driveitem-get.md", ["Files.Read"]]]) }));
});

test("reminders require a quoted /me HTTP example, literal argument case and version-local delegated permission", () => {
  for (const v of ["v1.0", "beta"]) {
    const page = ['|startDateTime|String|ISO 8601 format|', '|endDateTime|String|ISO 8601 format|',
      '# [HTTP](#tab/http)', '<!-- {', '  "blockType": "request",', '  "name": "user_reminderview"', '}-->',
      '```msgraph-interactive', 'GET https://graph.microsoft.com/' + v +
        "/me/reminderView(startDateTime='2017-06-05T10:00:00.0000000',endDateTime='2017-06-11T11:00:00.0000000')", '```'].join("\n");
    const key = v + ":api/user-reminderview.md";
    const evidence = { sources: [], pageScopes: new Map([[key, ["Calendars.ReadBasic"]]]) };
    const { source } = reminderEvidence(v, page, evidence);
    assert.equal(source.id, key + "#GET /me/reminderView(startDateTime='{}',endDateTime='{}')");
    for (const invalid of [page + page, page.replace("/me/", "/users/{id}/"), page.replace(v + "/me/", "wrong/me/"),
      page.replace("(startDateTime", "(StartDateTime"), page.replace("='2017", "=2017"), page.replace("ISO 8601", "other")]) {
      assert.throws(() => reminderEvidence(v, invalid, evidence));
    }
    assert.throws(() => reminderEvidence(v, page, { ...evidence, sources: [source] }));
    assert.throws(() => reminderEvidence(v, page, { ...evidence, pageScopes: new Map([[key, ["Calendars.Read"]]]) }));
  }
});
