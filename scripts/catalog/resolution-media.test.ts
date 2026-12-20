import assert from "node:assert/strict";
import test from "node:test";
import { reads } from "../../packages/graph/src/reads/files.ts";
import type { Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { mediaEvidence, stream } from "./resolution-media.ts";

const item = "/drives/{drive-id}/items/{driveItem-id}";
const metadata: Source = {
  kind: "operation", version: "v1.0", id: "v1.0:drives.GetItems", operationId: "drives.GetItems",
  topic: "Files", subgroup: "items", method: "GET", path: item, selector: "drives", documentation: ["driveitem-get"],
  scopes: ["Files.Read"], parameters: [], unusual: false, grouped: [], body: false,
};
const source: Source = { ...metadata, version: "beta", id: stream, operationId: "drives.GetItemsContentStream",
  path: item + "/contentStream", documentation: ["driveitem-get-contentstream"] };
const helper = { operationId: "drives.GetItems", version: "v1.0", method: "GET", path: item, documentation: "driveitem-get",
  scope: "Files.Read", consumer: source.operationId, authority: "files.text", body: null };
const rules = {
  binary: "textRange", ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", parents: ["driveId"], from: ["files.drive.root.children.list"] } },
  binaryHelpers: [helper],
};
const transport: Transport = {
  id: helper.authority, authority: helper.authority, method: "GET", effect: "read", path: source.path,
  version: "beta", target: "drives", operationId: helper.consumer, scope: "Files.Read", paging: "single",
  documentation: "driveitem-get-contentstream", preconditions: JSON.stringify(rules),
  projection: JSON.stringify({ base64: "string", mediaType: "string", offset: "number", total: "number" }),
};

test("a bounded content read binds the metadata GET to its own file producer, authority and version", () => {
  const registry = new Map(reads.map(({ transport: t }) => [t.id, { ...t,
    preconditions: JSON.stringify({ ...JSON.parse(t.preconditions), fileEvidence: true }) }]));
  const verify = (changes: object) => mediaEvidence({ ...transport, preconditions: JSON.stringify({ ...rules, ...changes }) },
    source, registry, id => id === metadata.id ? { source: metadata, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/driveitem-get.md", ["Files.Read"]]]));
  assert.deepEqual(verify({}), [metadata.id]);
  for (const drift of [{ version: "beta" }, { consumer: "other" }, { authority: "files.any" }, { body: {} }]) {
    assert.throws(() => verify({ binaryHelpers: [{ ...helper, ...drift }] }));
  }
  assert.throws(() => verify({ binary: "textDownload" }));
  assert.throws(() => verify({ binaryHelpers: [] }));
  registry.delete("files.drive.root.children.list");
  assert.throws(() => verify({}), /missing workbook producer/);
});
