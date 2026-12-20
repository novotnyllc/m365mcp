import { driveWorkbookProof } from "./resolution-drive-workbook.ts";
import assert from "node:assert/strict";
import type { Consumes } from "../../packages/graph/src/references.ts";
import { assetTemplate, listingOnly, workbookTask } from "./resolution-workbook-assets.ts";
import { numericFunction } from "./provenance-functions.ts";
import type { Transport } from "./resolution.ts";
import type { Source } from "./families.ts";

const item = "/me/drive/items/{driveItem-id}";
const steps = [
  ["GET", item, "driveitem-get", "Files", "read", null],
  ["POST", item + "/workbook/createSession", "workbook-createsession", "Excel", "create session", { persistChanges: false }],
  ["POST", item + "/workbook/closeSession", "workbook-closesession", "Excel", "close session", null],
] as const;

function workbookChange(transport: Transport) {
  const comment = transport.id === "excel.comments.create" && transport.method === "POST" &&
    transport.path === item + "/workbook/comments" && transport.version === "beta" && transport.effect === "write" &&
    transport.operationId === "beta:api/workbookcomment-post-comments.md#POST /me/drive/items/{}/workbook/comments";
  const add = transport.id === "excel.worksheets.add" && transport.method === "POST" &&
    transport.path === item + "/workbook/worksheets/add" && transport.version === "v1.0" && transport.effect === "write" &&
    transport.operationId === "v1.0:api/worksheetcollection-add.md#POST /me/drive/items/{}/workbook/worksheets/add";
  return (comment || add) && transport.target === "me" && transport.authority === transport.id && transport.scope === "Files.ReadWrite";
}

// Only non-persistent reads use sessions. The comment action checks private
// file metadata without opening a session or granting a standalone read.
export function workbookEvidence(transport: Transport, topic: string,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  const { workbookHelpers } = JSON.parse(transport.preconditions);
  if (topic !== "Excel") {
    assert(workbookHelpers === undefined, "unexpected workbook helpers");
    return;
  }
  if (transport.target === "drives") return driveWorkbookProof(transport, lookup, pages);
  const read = transport.path.startsWith(item + "/workbook/") && (transport.method === "GET" || numericFunction(transport)) &&
    (transport.version === "v1.0" || workbookTask(transport)) && transport.effect === "read";
  assert((workbookChange(transport) || read) && transport.scope === "Files.ReadWrite" &&
    transport.target === "me" && transport.authority === transport.id, "unreviewed workbook consumer");
  const version = read ? transport.version : "v1.0";
  const expected = (read ? steps : [steps[0]]).map(([method, path, documentation, area, effect, body]) => {
    const normalized = path.replace("{driveItem-id}", "{}");
    const page = version + ":api/" + documentation + ".md";
    const operationId = page + "#" + method + " " + normalized;
    const row = lookup(operationId);
    assert(row && row.group.status === "review" && row.group.effect === effect &&
      row.source.topic === area && row.source.kind === "documentation" && row.source.version === version &&
      row.source.id === operationId && row.source.documentation === documentation &&
      row.source.method === method && row.source.path === normalized &&
      row.source.scopes.includes(transport.scope) && pages.get(page)?.includes(transport.scope),
    "unverified workbook helper " + operationId);
    return { operationId, version, method, path, documentation, scope: transport.scope,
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
  const named = "files.drive.root.byName.get";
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
  function walk(binding: { consumes?: Consumes }, rootList = false, direct = false) {
    assert.deepEqual(binding.consumes?.driveId, { kind: "files.drive", from: [drive] }, "wrong workbook drive source");
    if (rootList) return;
    const ref = binding.consumes?.driveItemId;
    assert(ref?.kind === "files.driveItem" && Array.isArray(ref.from) && ref.from.length && !ref.global,
      "missing workbook item source");
    assert.deepEqual(ref.parents, ["driveId"], "unbound workbook item");
    for (const id of ref.from) {
      if (id === named) {
        const sheetList = consumer.id === "excel.worksheets.list" && consumer.method === "GET" &&
          consumer.version === "v1.0" && consumer.path === item + "/workbook/worksheets" &&
          consumer.operationId === "v1.0:api/workbook-list-worksheets.md#GET /me/drive/items/{}/workbook/worksheets" &&
          consumer.effect === "read" && consumer.scope === "Files.ReadWrite";
        const media = snapshot === "fileEvidence" && consumer.operationId === "drives.GetItemsContentStream" &&
          consumer.version === "beta" && consumer.effect === "read" && consumer.method === "GET" &&
          ["files.textRange", "files.document.docx", "files.document.pptx", "files.document.xlsx"].includes(consumer.id);
        assert(direct && (sheetList || workbookChange(consumer) || media), "unexpected exact-name consumer");
        const parent = producer("files.drive.root.get", "/me/drive/root");
        assert.deepEqual(parent, { args: { driveId: "driveId" }, produces: { field: "id", kind: "files.driveRoot" },
          consumes: { driveId: { kind: "files.drive", from: [drive] } }, rootEvidence: true, localItem: true,
          matchArgs: { "parentReference.driveId": "driveId" } });
        const lookup = producer(named, "/drives/{drive-id}/root:/{item-path}");
        assert.deepEqual(lookup, { args: { driveId: "driveId", driveItemId: "driveItemId", name: "text" },
          ids: { "drive-id": "driveId" }, produces: { field: "id", kind: "files.driveItem" },
          consumes: { driveId: { kind: "files.drive", from: [drive] },
            driveItemId: { kind: "files.driveRoot", from: ["files.drive.root.get"], parents: ["driveId"] } },
          fileEvidence: true, localItem: true, matchArgs: { "parentReference.driveId": "driveId", "parentReference.id": "driveItemId" } });
        seen.add(named);
        continue;
      }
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
  walk(JSON.parse(consumer.preconditions), false, true);
  assert(seen.has(root) || seen.has(named) && !seen.has(nested), "workbook item producer cycle has no root");
}

// The resource key is an opaque ID from a specific list. The service also
// accepts a name in that slot, but the reviewed reader never accepts names.
export function workbookTemplate(t: Transport, registry: ReadonlyMap<string, Transport>) {
  if (!t.path.startsWith(item + "/workbook/")) return;
  const tail = t.path.slice((item + "/workbook/").length);
  const asset = assetTemplate(t, tail, registry);
  if (asset) return asset;
  const [collection, slot, ...parts] = tail.split("/");
  if (t.id === "excel.worksheets.add" && tail === "worksheets/add" && t.method === "POST") return;
  if (slot === undefined || (collection !== "worksheets" && collection !== "tables")) return;
  const sheet = collection === "worksheets";
  const range = parts[0] === "range(address='{address}')";
  const suffix = parts.slice(range ? 1 : 0).join("/");
  const allowed = range ? ["", "format", "format/font", "format/fill", "format/borders"] :
    sheet ? ["", "tables", "charts", "pivotTables", "protection", "usedRange"] :
      ["", "columns", "rows", "range", "headerRowRange", "dataBodyRange", "totalRowRange", "sort"];
  assert(!tail.endsWith("/") && (!range || sheet) && slot === "{id|name}" && allowed.includes(suffix) &&
    t.version === "v1.0" && t.method === "GET" && t.scope === "Files.ReadWrite" && t.effect === "read" && t.target === "me",
  "unsupported workbook selector");
  const name = sheet ? "worksheetId" : "tableId";
  const kind = sheet ? "excel.worksheet" : "excel.table";
  const producer = "excel." + collection + ".list";
  const entry = registry.get(producer);
  assert(entry && entry.id === producer && entry.authority === producer && entry.version === t.version &&
    entry.path === item + "/workbook/" + collection && entry.method === "GET" && entry.paging === "page" &&
    entry.scope === t.scope && entry.effect === "read", "missing workbook list producer");
  const { args, ids, consumes } = JSON.parse(t.preconditions);
  assert.deepEqual(args, { driveId: "driveId", driveItemId: "driveItemId", [name]: sheet ? "bracedGuid" : "id",
    ...(range && { address: "a1" }) });
  assert.deepEqual(ids, { "driveItem-id": "driveItemId", "id|name": name });
  const parent = JSON.parse(entry.preconditions);
  assert.deepEqual(parent.produces, { kind, field: "id" });
  const namedPreflight = "role" in t && t.role === "preflight" && t.authority === "excel.comments.create" &&
    consumes?.driveItemId?.from?.includes("files.drive.root.byName.get");
  const source = sheet && !namedPreflight ? listingOnly(parent.consumes) : parent.consumes;
  assert.deepEqual(consumes, { ...source, [name]: { kind, from: [producer], parents: ["driveId", "driveItemId"] } });
  return t.path.replace("{driveItem-id}", "{}").replace("{id|name}", "{}").replace("{address}", "<address>");
}
