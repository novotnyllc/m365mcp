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
