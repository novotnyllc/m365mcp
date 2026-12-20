import assert from "node:assert/strict";
import { template } from "./docs.ts";
import { documentationSource, type Evidence } from "./families.ts";

// This table supplies locations, never grants or equivalence between selectors.
const rootChildren = "/drives/{drive-id}/root/children";
const common = [
  "/me/drive", "/me/drives", "/drives/{drive-id}", rootChildren, "/me/drive/items/{item-id}",
  "/me/drive/special/{special-id}", "/users/{user-id}/drive", "/groups/{group-id}/drive", "/shares/{share-id}",
];
const sites = ["/sites/{site-id}/drive", "/sites/{site-id}/drives"];

export function resourceEvidence(version: "v1.0" | "beta", page: string, { sources, pageScopes }: Evidence) {
  const heading = "## Commonly accessed resources";
  assert.equal(page.split(heading).length, 2, "missing or repeated OneDrive overview");
  const table = page.split(heading)[1]?.split("\n\n").find(p => p.startsWith("| Path"));
  assert(table, "missing OneDrive resource table");
  const rows = Array.from(table.matchAll(/^\|\s*`([^`]+)`\s*\|\s*([^|\n]+)\|?$/gm), m => ({
    path: m[1], meaning: m[2]?.trim(),
  }));
  assert.deepEqual(rows.map(row => row.path), version === "v1.0" ? [...common, ...sites] : common,
    "review changed OneDrive resource locations");
  const pageId = version + ":resources/onedrive.md";
  const aliases = rows.map(({ path, meaning }) => {
    assert(path);
    const request = template("GET", path);
    const matches = sources.filter(s => s.version === version && s.method === "GET" && s.path &&
      template("GET", s.path) === request);
    if (path !== rootChildren) {
      assert(matches.length === 1 && matches[0], "ambiguous or missing overview location " + path);
      return { path, sourceId: matches[0].id };
    }
    assert.equal(matches.length, 0, "retire redundant overview omission");
    assert.equal(meaning, "Enumerate the **DriveItem** resources in the root of a specific **Drive**.");
    return { path, sourceId: pageId + "#" + request };
  });

  // Both pins describe the GET and its permissions on the API page and the
  // exact root selector in the overview. No path-addressed examples qualify.
  const operation = sources.find(s => s.id === version + ":drives.items.ListChildren");
  const slug = "driveitem-list-children";
  assert(operation?.kind === "operation" && operation.version === version && operation.topic === "Files" &&
    operation.method === "GET" && operation.path === "/drives/{drive-id}/items/{driveItem-id}/children" &&
    operation.documentation.includes(slug) && operation.scopes.includes("Files.Read") &&
    pageScopes.get(version + ":api/" + slug + ".md")?.includes("Files.Read"), "missing item children GET or delegated evidence");
  const request = template("GET", rootChildren);
  const source = documentationSource(version, slug, ["Files.Read"], { request, topic: "Files", subgroup: "root/children" });
  return { pageId, aliases, operation: operation.id, source: { ...source, id: pageId + "#" + request } };
}

// Link the existing OpenAPI row only. The stable overview names the ID selector
// in prose, so verify its same-page sample key and entire GET URL together.
export function siteEvidence(version: "v1.0" | "beta", resource: string, api: string, { sources, pageScopes }: Evidence) {
  const row = sources.find(s => s.id === version + ":sites.site.GetSite");
  const page = version + ":api/site-get.md";
  assert(row?.kind === "operation" && row.topic === "SharePoint" && row.method === "GET" &&
    row.version === version && row.path === "/sites/{site-id}" && row.operationId === "sites.site.GetSite" &&
    !row.documentation.length && !row.scopes.length && pageScopes.get(page)?.includes("Sites.Read.All"),
  "review changed site ID proof");
  if (version === "beta") {
    assert(/^\| +\[Get\]\(\.\.\/api\/site-get\.md\) +\| GET \/sites\/\{site-id\} +\|$/m.test(resource),
      "missing beta site ID method");
  } else {
    assert(/^\| \[Get site\]\[\] +\| site \| Access a sharePoint site using the siteId\.\|$/m.test(resource) &&
      /^\[Get site\]: \.\.\/api\/site-get\.md$/m.test(resource), "missing stable site ID method");
    const example = api.split("### Example 1: Get a site using the site ID\n")[1]?.split("# [C#]")[0];
    const key = /"name": "get-site", "scopes": "sites.read.all", "sampleKeys": \["([^"]+)"\]/.exec(example ?? "")?.[1];
    assert(key && /^contoso\.sharepoint\.com(?:,[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}){2}$/i.test(key) &&
      example?.split("\n").includes("GET https://graph.microsoft.com/v1.0/sites/" + key), "invalid site ID example");
  }
  return { resource: version + ":resources/site.md", page,
    source: { ...row, documentation: ["site-get"], scopes: ["Sites.Read.All"] } };
}

// These pages put the account type in a column. Keep permission evidence
// attached to a single selector even when a page serves multiple calendars.
export function calendarEvidence(version: string, slug: "calendar-get" | "calendar-list-events", page: string,
  { sources, pageScopes }: Evidence) {
  const key = version + ":api/" + slug + ".md";
  const rows = page.split("\n").filter(line => line.startsWith("|")).map(line => line.split("|").map(c => c.trim()));
  const headers = rows.filter(r => r[1] === "Calendar");
  assert(headers.length === 1 && headers[0]?.[2] === "Delegated (work or school account)" &&
    pageScopes.get(key)?.length === 0, "changed calendar permission matrix");
  const suffix = slug === "calendar-get" ? "" : "/events";
  const userPaths = ["/me", "/users/{}"].flatMap(root =>
    ["/calendar", "/calendars/{}", "/calendarGroups/{}/calendars/{}"].map(ending => root + ending));
  const links = sources.flatMap(source => {
    if (source.kind !== "operation" || source.version !== version || !source.documentation.includes(slug)) return [];
    const path = template("GET", source.path).slice(4);
    const group = path === "/groups/{}/calendar" + suffix;
    assert(source.topic === "Calendar" && source.method === "GET" && (group || userPaths.some(p => path === p + suffix)),
      "unrecognized calendar selector");
    const cells = rows.filter(r => r[1] === (group ? "group calendar" : "user calendar"));
    const scopes = group ? ["Group.Read.All", "Group.ReadWrite.All"] :
      ["Calendars.ReadBasic", "Calendars.Read", "Calendars.ReadWrite"];
    assert(cells.length === 1 && cells[0]?.[2] === scopes.join(", "), "changed calendar work-account scopes");
    return [{ page: key + "#" + source.id, scopes, source: { ...source, scopes: [...new Set([...source.scopes, ...scopes])].sort() } }];
  });
  return links;
}

// The optional query marker in this introductory template is not a path
// character. Do not widen matching to $value, a resource, or a shared page.
export function noteEvidence(version: string, page: string, { sources, pageScopes }: Evidence) {
  const row = sources.find(s => s.id === version + ":me.onenote.GetPagesContent");
  const key = version + ":api/page-get.md";
  const section = page.split("**Getting page content**")[1]?.split("## Permissions")[0];
  assert(row?.kind === "operation" && row.topic === "OneNote" && row.method === "GET" &&
    row.version === version && row.path === "/me/onenote/pages/{onenotePage-id}/content" &&
    row.operationId === "me.onenote.GetPagesContent" && !row.documentation.length && !row.scopes.length &&
    section?.split("\n").includes("GET /me/onenote/pages/{id}/content[?includeIDs=true]") &&
    pageScopes.get(key)?.includes("Notes.Read"), "review changed OneNote content evidence");
  assert(pageScopes.get(key)?.includes("Notes.Read.All"), "review shared page content permission");
  const scopes = ["Notes.Read", "Notes.Read.All"];
  return { page: key, source: { ...row, documentation: ["page-get"], scopes } };
}

// The permissions table is indexed by the containing resource. A message
// attachment must not inherit event, group post, or application permissions.
export function messageAttachmentEvidence(version: string, page: string, { sources }: Evidence, folder = false) {
  const key = version + ":api/attachment-get.md";
  const operation = folder ? "me.mailFolders.messages.GetAttachments" : "me.messages.GetAttachments";
  const path = "/me" + (folder ? "/mailFolders/{mailFolder-id}" : "") + "/messages/{message-id}/attachments/{attachment-id}";
  const line = "GET " + path.replace(/\{[\w-]+\}/g, "{id}");
  const matches = sources.filter(s => s.id === version + ":" + operation);
  assert.equal(matches.length, 1, "missing or duplicate message attachment source");
  const [row] = matches;
  const [permissions, request] = page.split("## Permissions\n")[1]?.split("## HTTP request\n") ?? [];
  const table = permissions?.split("\n").filter(line => line.startsWith("|"));
  assert(table?.[0] === "| Supported resource | Delegated (work or school account) | Delegated (personal Microsoft account) | Application |" &&
    table.filter(line => line.startsWith("| [message]")).length === 1 &&
    table.includes("| [message](../resources/message.md) | Mail.Read | Mail.Read | Mail.Read |") &&
    request?.split("\n## ")[0]?.split("\n").filter(value => value === line).length === 1 &&
    row?.kind === "operation" && row.topic === "Mail" && row.method === "GET" && row.version === version &&
    row.path === path && row.operationId === operation &&
    row.documentation.includes("attachment-get") && !row.scopes.length, "review message attachment permission table");
  const scopes = ["Mail.Read"];
  return { page: key + "#" + row.id, scopes, source: { ...row, scopes } };
}

// The concept documents a literal Inbox, including its OData spelling. It
// does not establish the same permission for an arbitrary folder selector.
export function sharedInboxEvidence(page: string) {
  const slug = "outlook-share-messages-folders";
  const key = "v1.0:concepts/" + slug + ".md";
  const inbox = "/users/{}/mailfolders('Inbox')";
  const lines = page.split("\n");
  assert(lines.includes("Use the delegated permissions, `Mail.Read.Shared` or `Mail.ReadWrite.Shared`, to respectively read or write messages in a shared or delegated folder.") &&
    page.includes("hasn't shared his Inbox") && page.includes("nor has he delegated his mailbox") &&
    page.includes("those GET operations return an error") && page.includes("in Microsoft Graph v1.0"),
  "review shared Inbox delegation evidence");
  return ["", "/messages", "/messages/{}"].map(suffix => {
    const request = "GET " + inbox + suffix;
    const example = request.replace("/users/{}", "users/{Garth-userId | Garth-userPrincipalName}").replace("{}", "{id}");
    assert.equal(lines.filter(line => line === example).length, 1, "missing or duplicate shared Inbox example");
    const source = documentationSource("v1.0", slug, ["Mail.Read.Shared"], { topic: "Mail", subgroup: "shared-inbox", request });
    return { page: key, source: { ...source, id: key + "#" + request } };
  });
}

// Only literal requests from the version's own examples. The generated
// /places/graph.* casts and arbitrary substitutions for {placeType} stay separate.
export function placeEvidence(version: string, page: string, { sources, pageScopes }: Evidence) {
  const pageId = version + ":api/place-list.md";
  const templateId = pageId + "#GET /places/{}";
  const scoped = sources.find(row => row.id === templateId);
  assert(scoped?.kind === "documentation" && scoped.documentation === "place-list" && scoped.topic === "Calendar" &&
    scoped.scopes.includes("Place.Read.All") && pageScopes.get(pageId)?.includes("Place.Read.All") &&
    page.includes("\nGET /places/{placeType}\n"), "missing typed place listing evidence");
  return ["room", "roomlist", "workspace"].map(type => {
    const path = "/places/microsoft.graph." + type;
    const example = "get_all_" + type + "s";
    const request = ["  \"blockType\": \"request\",", '  "name": "' + example + '"', "}-->",
      "```msgraph-interactive", "GET https://graph.microsoft.com/" + version + path, "```"].join("\n");
    assert(page.split(request).length === 2, "missing or duplicate typed place request " + type);
    const source = documentationSource(version, "place-list", ["Place.Read.All"], {
      topic: "Calendar", subgroup: "places", request: "GET " + path,
    });
    assert(!sources.some(row => row.method === "GET" && row.version === version && row.path === path),
      "typed place request already inventoried");
    return { pageId, templateId, example, source };
  });
}

// The HTTP table covers item and path selectors. The request example is the
// only proof here for the signed-in user's own root, without any drive ID.
export function ownRootEvidence(page: string, { sources, pageScopes }: Evidence) {
  const pageId = "v1.0:api/driveitem-get.md";
  const example = "get-drive-root";
  const request = "GET /me/drive/root";
  const block = ['<!-- { "blockType": "request", "name": "get-drive-root", "tags": "service.graph" }-->',
    "", "```msgraph-interactive", request, "```"].join("\n");
  assert(page.split(block).length === 2 && pageScopes.get(pageId)?.includes("Files.Read"),
    "missing signed-in drive root example or delegated permission");
  const source = documentationSource("v1.0", "driveitem-get", ["Files.Read"], { topic: "Files", subgroup: "root", request });
  assert(!sources.some(s => s.version === "v1.0" && s.method === "GET" && s.path === source.path), "root already indexed");
  return { pageId, example, source };
}

// The example uses quoted lower-case parameter names on /me. Neither the
// unquoted /users template nor the generated upper-case path is an alias.
export function reminderEvidence(version: string, page: string, { sources, pageScopes }: Evidence) {
  const pageId = version + ":api/user-reminderview.md";
  const example = "user_reminderview";
  const path = "/me/reminderView(startDateTime='{}',endDateTime='{}')";
  const block = ['# [HTTP](#tab/http)', '<!-- {', '  "blockType": "request",', '  "name": "user_reminderview"',
    '}-->', '```msgraph-interactive', 'GET https://graph.microsoft.com/' + version +
      "/me/reminderView(startDateTime='2017-06-05T10:00:00.0000000',endDateTime='2017-06-11T11:00:00.0000000')", '```'].join("\n");
  assert((version === "beta" || version === "v1.0") && page.split(block).length === 2 &&
    pageScopes.get(pageId)?.includes("Calendars.ReadBasic") &&
    ["startDateTime", "endDateTime"].every(key => page.split("\n").some(line =>
      line.startsWith("|" + key + "|String|") && line.includes("ISO 8601 format"))),
  "review signed-in reminder request, date parameters or permission");
  assert(!sources.some(row => row.version === version && row.method === "GET" &&
    row.path && template("GET", row.path) === "GET " + path), "reminder request already inventoried");
  const source = documentationSource(version, "user-reminderview", ["Calendars.ReadBasic"], {
    topic: "Calendar", subgroup: "calendar", request: "GET " + path,
  });
  return { pageId, example, source };
}
