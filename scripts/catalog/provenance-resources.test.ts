import assert from "node:assert/strict";
import test from "node:test";
import { classify } from "./families.ts";
import { area } from "./areas/files.ts";
import { resourceEvidence } from "./provenance-resources.ts";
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
