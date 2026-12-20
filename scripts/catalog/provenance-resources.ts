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
