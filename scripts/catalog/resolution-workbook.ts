import assert from "node:assert/strict";
import type { Consumes } from "../../packages/graph/src/references.ts";
import { numericFunction } from "./provenance-functions.ts";
import type { Transport } from "./resolution.ts";
import type { Source } from "./families.ts";

const item = "/me/drive/items/{driveItem-id}";
const steps = [
  ["GET", item, "driveitem-get", "Files", "read", null],
  ["POST", item + "/workbook/createSession", "workbook-createsession", "Excel", "create session", { persistChanges: false }],
  ["POST", item + "/workbook/closeSession", "workbook-closesession", "Excel", "close session", null],
] as const;

// These calls are private to a single non-persistent workbook read. They do not
// grant a file read or independently authorize either session endpoint.
export function workbookEvidence(transport: Transport, topic: string,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  const { workbookHelpers } = JSON.parse(transport.preconditions);
  if (topic !== "Excel") {
    assert(workbookHelpers === undefined, "unexpected workbook helpers");
    return;
  }
  assert(transport.path.startsWith(item + "/workbook/") && (transport.method === "GET" || numericFunction(transport)) &&
    transport.version === "v1.0" && transport.scope === "Files.ReadWrite" && transport.effect === "read" &&
    transport.target === "me" && transport.authority === transport.id, "unreviewed workbook consumer");
  const expected = steps.map(([method, path, documentation, area, effect, body]) => {
    const normalized = path.replace("{driveItem-id}", "{}");
    const page = "v1.0:api/" + documentation + ".md";
    const operationId = page + "#" + method + " " + normalized;
    const row = lookup(operationId);
    assert(row && row.group.status === "review" && row.group.effect === effect &&
      row.source.topic === area && row.source.kind === "documentation" && row.source.version === "v1.0" &&
      row.source.id === operationId && row.source.documentation === documentation &&
      row.source.method === method && row.source.path === normalized &&
      row.source.scopes.includes(transport.scope) && pages.get(page)?.includes(transport.scope),
    "unverified workbook helper " + operationId);
    return { operationId, version: "v1.0", method, path, documentation, scope: transport.scope,
      consumer: transport.operationId, authority: transport.id, body };
  });
  assert.deepEqual(workbookHelpers, expected, "workbook helper drift");
  return expected.map(step => step.operationId);
}

// Compiling a consumer does not prove that its producers are registered. Walk
// the typed item references back to an owned drive and a reachable root list.
export function verifyWorkbookChain(consumer: Transport, registry: ReadonlyMap<string, Transport>,
  snapshot: "fileEvidence" | "workbookEvidence" = "workbookEvidence") {
  const root = "files.drive.root.children.list";
  const nested = "files.drive.item.children.list";
  const drive = "files.drives.list";
  function producer(id: string, path: string) {
    const entry = registry.get(id);
    assert(entry && entry.id === id && entry.authority === id && entry.path === path && entry.method === "GET" &&
      entry.effect === "read" && entry.version === "v1.0" && entry.scope === "Files.Read", "missing workbook producer " + id);
    return JSON.parse(entry.preconditions);
  }
  const own = producer(drive, "/me/drives");
  assert(own.ownDrive === true, "unverified workbook drive");
  assert.deepEqual(own.produces, { field: "id", kind: "files.drive" });
  const seen = new Set<string>();
  function walk(binding: { consumes?: Consumes }, rootList = false) {
    assert.deepEqual(binding.consumes?.driveId, { kind: "files.drive", from: [drive] }, "wrong workbook drive source");
    if (rootList) return;
    const ref = binding.consumes?.driveItemId;
    assert(ref?.kind === "files.driveItem" && Array.isArray(ref.from) && ref.from.length && !ref.global,
      "missing workbook item source");
    assert.deepEqual(ref.parents, ["driveId"], "unbound workbook item");
    for (const id of ref.from) {
      assert(id === root || id === nested, "unexpected workbook item producer");
      if (seen.has(id)) continue;
      seen.add(id);
      const child = producer(id, "/drives/{drive-id}/" + (id === root ? "root" : "items/{driveItem-id}") + "/children");
      assert(child[snapshot] === true && child.localItem === true &&
        child.matchArgs?.["parentReference.driveId"] === "driveId", "missing local workbook snapshot");
      assert.deepEqual(child.produces, { field: "id", kind: "files.driveItem" });
      walk(child, id === root);
    }
  }
  walk(JSON.parse(consumer.preconditions));
  assert(seen.has(root), "workbook item producer cycle has no root");
}
