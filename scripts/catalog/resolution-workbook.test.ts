import assert from "node:assert/strict";
import test from "node:test";
import { documentationSource, type Source } from "./families.ts";
import { resolvePending, type Transport } from "./resolution.ts";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { reads } from "../../packages/graph/src/reads/files.ts";
import { verifyWorkbookChain, workbookEvidence, workbookTemplate } from "./resolution-workbook.ts";

const root = "/me/drive/items/{driveItem-id}";
const authority = "excel.worksheets";
const scope = "Files.ReadWrite";
const consumer = "v1.0:api/worksheet-list.md#GET /me/drive/items/{}/workbook/worksheets";
const rows = new Map<string, { source: Source; group: { status: string; effect: string } }>();
const pages = new Map<string, string[]>();
function helper(method: string, path: string, slug: string, effect: string, body: unknown) {
  const source = documentationSource("v1.0", slug, [scope], {
    topic: method === "GET" ? "Files" : "Excel", subgroup: "item", request: method + " " + path.replace("{driveItem-id}", "{}"),
  });
  rows.set(source.id, { source, group: { status: "review", effect } });
  pages.set("v1.0:api/" + slug + ".md", [scope]);
  return { operationId: source.id, version: "v1.0", method, path, documentation: slug, scope, consumer, authority, body };
}
const get = helper("GET", root, "driveitem-get", "read", null);
const open = helper("POST", root + "/workbook/createSession", "workbook-createsession", "create session", { persistChanges: false });
const close = helper("POST", root + "/workbook/closeSession", "workbook-closesession", "close session", null);
const transport: Transport = {
  id: authority, operationId: consumer, authority, version: "v1.0", method: "GET", scope, effect: "read",
  target: "me", documentation: "worksheet-list", path: root + "/workbook/worksheets", paging: "page",
  projection: "{}", preconditions: JSON.stringify({ workbookHelpers: [get, open, close] }),
};

test("workbook reads bind the three private helpers to their exact own-drive source and nonpersistent body", () => {
  const verify = (entry: Transport) => workbookEvidence(entry, "Excel", key => rows.get(key), pages);
  assert.deepEqual(verify(transport), [...rows.keys()]);
  for (const step of [{ body: { persistChanges: true } }, { consumer: "other" }, { authority: "other" },
    { method: "GET" }, { path: "/drives/{}/items/{}" }, { scope: "Files.Read" }]) {
    assert.throws(() => verify({ ...transport, preconditions: JSON.stringify({ workbookHelpers: [get, { ...open, ...step }, close] }) }));
  }
  assert.throws(() => verify({ ...transport, preconditions: "{}" }));
  assert.throws(() => verify({ ...transport, version: "beta" }));
  assert.throws(() => workbookEvidence(transport, "Excel", id => rows.get(id), new Map()));
  assert.throws(() => workbookEvidence(transport, "Excel", () => undefined, pages));
});

test("eligibility cannot silently remove a helper or unreviewed source", () => {
  const source = rows.get(get.operationId)?.source;
  assert(source);
  const pending = { sourceId: source.id, kind: "pending" as const };
  const evidence = { sources: [source], pageScopes: pages };
  assert.equal(resolvePending([pending], evidence, new Set())[0]?.kind, "pending");
  assert.throws(() => resolvePending([pending], { ...evidence, sources: [] }, new Set()));
  const denied = { sources: [{ ...source, scopes: [] }], pageScopes: new Map([["v1.0:api/driveitem-get.md", []]]),
    unsupported: new Set(["v1.0:api/driveitem-get.md"]) };
  assert.equal(resolvePending([pending], denied, new Set())[0]?.kind, "excluded");
  assert.throws(() => resolvePending([pending, { sourceId: consumer, kind: "selected", preflights: [source.id] }],
    denied, new Set()), /ineligible/);
});

test("the compiled helper list requires reachable drive and snapshot producers", () => {
  const sheet = defineRead({
    op: authority, scope, method: "GET", target: "me", effect: "read", version: "v1.0", paging: "page",
    topic: "excel.worksheets", source: "Excel", terms: "worksheets", description: "List worksheets.", revision: "1",
    label: { en: "Worksheets", es: "Hojas", ja: "シート" }, fields: { name: "string" }, workbook: true,
    operationId: consumer, documentation: transport.documentation, path: transport.path,
    args: { driveId: "driveId", driveItemId: "driveItemId" }, ids: { "driveItem-id": "driveItemId" },
    example: { driveId: "b!local", driveItemId: "book" },
    consumes: {
      driveId: { kind: "files.drive", from: ["files.drives.list"] },
      driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"] },
    },
  }).transport;
  assert.deepEqual(workbookEvidence(sheet, "Excel", key => rows.get(key), pages), [...rows.keys()]);
  const byId = new Map(reads.map(r => [r.transport.id, r.transport]));
  verifyWorkbookChain(sheet, byId);
  for (const id of ["files.drives.list", "files.drive.root.children.list", "files.drive.item.children.list"]) {
    const incomplete = new Map(byId);
    incomplete.delete(id);
    assert.throws(() => verifyWorkbookChain(sheet, incomplete), /missing workbook producer/);
  }
});

test("workbook item template binds the exact list producer and treats A1 only as an address", () => {
  for (const sheet of [true, false]) {
    const collection = sheet ? "worksheets" : "tables";
    const name = sheet ? "worksheetId" : "tableId";
    const kind = sheet ? "excel.worksheet" : "excel.table";
    const producer = "excel." + collection + ".list";
    const parent = { ...transport, id: producer, authority: producer, path: root + "/workbook/" + collection,
      preconditions: JSON.stringify({ produces: { kind, field: "id" } }) };
    const registry = new Map([[producer, parent]]);
    const binding = { args: { driveId: "driveId", driveItemId: "driveItemId", [name]: sheet ? "bracedGuid" : "id",
      ...(sheet && { address: "a1" }) }, ids: { "driveItem-id": "driveItemId", "id|name": name },
      consumes: { [name]: { kind, from: [producer], parents: ["driveId", "driveItemId"] } } };
    const path = parent.path + "/{id|name}" + (sheet ? "/range(address='{address}')/format" : "/rows");
    const entry = { ...transport, path, preconditions: JSON.stringify(binding) };
    assert.equal(workbookTemplate(entry, registry), "/me/drive/items/{}/workbook/" + collection + "/{}" +
      (sheet ? "/range(address='<address>')/format" : "/rows"));
    assert.throws(() => workbookTemplate(entry, new Map()), /producer/);
    assert.throws(() => workbookTemplate({ ...entry, path: path.replace("{id|name}", "{name}") }, registry), /selector/);
    for (const change of [{ consumes: {} }, { args: { ...binding.args, address: "text" } }, { ids: { name } }]) {
      assert.throws(() => workbookTemplate({ ...entry, preconditions: JSON.stringify({ ...binding, ...change }) }, registry));
    }
  }
});
