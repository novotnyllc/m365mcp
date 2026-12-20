import assert from "node:assert/strict";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const scope = "Files.ReadWrite";
const metadata = ["id", "name", "size", "file", "folder", "package", "remoteItem", "parentReference",
  "sharepointIds", "eTag", "cTag", "audio", "video", "image", "photo", "shared", "deleted", "malware",
  "pendingOperations", "specialFolder", "bundle", "createdBy", "lastModifiedBy"];
const base = "/me/drive/items/{driveItem-id}/workbook/";
const sheet = base + "worksheets/{id|name}";
const sourceId = "beta:api/workbookcomment-post-comments.md#POST /me/drive/items/{}/workbook/comments";

export function excelProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  if (t.id === "excel.worksheets.add") return worksheetProof(t);
  assert(t.id === "excel.comments.create" && t.authority === t.id && t.operationId === sourceId &&
    t.documentation === "workbookcomment-post-comments" && t.method === "POST" && t.version === "beta" &&
    t.effect === "write" && t.scope === scope && t.target === "me" && t.path === base + "comments" &&
    t.paging === "single" && p.guard === "workbookComment" && p.status === 201 && t.preflights.length === 2 &&
    p.args.additionalProperties === false, "unverified Excel comment");
  assert.deepEqual(Object.keys(p).sort(), ["args", "consumes", "fields", "fixed", "guard", "metadata",
    "preflights", "status", "workbookHelpers"]);
  assert.deepEqual(p.metadata, metadata);
  assert.deepEqual(p.args.required, ["driveId", "driveItemId", "worksheetId", "address", "content"]);
  assert.deepEqual(Object.keys(p.args.properties), p.args.required);
  assert.deepEqual(p.args.properties.address, { type: "string", pattern: "^[A-Z]{1,3}[1-9]\\d{0,6}$" });
  assert.deepEqual(p.args.properties.content, { type: "string", minLength: 1, maxLength: 500,
    pattern: "^[\\p{L}\\p{M}\\p{N} ,!?¿¡'’()—、。！？.-]+$" });
  assert.deepEqual(p.fields, ["address", "content"]);
  assert.deepEqual(p.fixed, { contentType: "plain" });
  assert.deepEqual(p.consumes, {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list", "files.drive.root.byName.get"],
      parents: ["driveId"] },
    worksheetId: { kind: "excel.worksheet", from: ["excel.worksheets.list"], parents: ["driveId", "driveItemId"] },
  });
  assert.deepEqual(JSON.parse(t.projection), ["id", "cellAddress", "content", "contentType", "richContent", "mentions"]);
  assert.deepEqual(p.preflights, t.preflights);
  const checks = t.preflights.map((get, index) => {
    const path = sheet + (index ? "/range(address='{address}')" : "");
    const documentation = index ? "range-get" : "worksheet-get";
    const normalized = path.replace("{driveItem-id}", "{}").replace("{id|name}", "{}").replace("{address}", "<address>");
    const lookup = "v1.0:api/" + documentation + ".md#GET " + normalized;
    assert(get.path === path && get.operationId === lookup && get.version === "v1.0" && get.target === "me" &&
      get.method === "GET" && get.scope === scope && get.consumer === sourceId && get.authority === t.id &&
      get.documentation === documentation, "unverified Excel lookup");
    assert.deepEqual(JSON.parse(get.projection), index ? ["address", "rowCount", "columnCount", "cellCount"] :
      ["id", "name", "visibility"]);
    assert.deepEqual(JSON.parse(get.preconditions), {
      args: { driveId: "driveId", driveItemId: "driveItemId", worksheetId: "bracedGuid", ...(index && { address: "a1" }) },
      ids: { "driveItem-id": "driveItemId", "id|name": "worksheetId" }, consumes: p.consumes,
    });
    return { sourceId: lookup, documentation, scope };
  });
  return { topic: "Excel", effect: "post", sourceId, checks };
}

function worksheetProof(t: ChangeTransport): Action {
  const primary = "v1.0:api/worksheetcollection-add.md#POST /me/drive/items/{}/workbook/worksheets/add";
  const lookup = "v1.0:api/workbook-list-worksheets.md#GET /me/drive/items/{}/workbook/worksheets";
  const p = JSON.parse(t.preconditions);
  const [get] = t.preflights;
  assert(t.authority === t.id && t.operationId === primary && t.documentation === "worksheetcollection-add" &&
    t.method === "POST" && t.version === "v1.0" && t.scope === scope && t.path === base + "worksheets/add" &&
    t.target === "me" && t.effect === "write" && t.paging === "single" && p.guard === "newWorksheet" &&
    p.status === 201 && p.args.additionalProperties === false && t.preflights.length === 1 && get &&
    get.path === base + "worksheets" && get.operationId === lookup && get.consumer === primary &&
    get.method === "GET" && get.target === "me" && get.scope === scope && get.version === "v1.0" &&
    get.authority === t.id && get.paging === "page", "unverified worksheet creation");
  assert.deepEqual(Object.keys(p).sort(), ["args", "consumes", "fields", "guard", "metadata", "preflights", "status", "workbookHelpers"]);
  assert.deepEqual(p.args.required, ["driveId", "driveItemId", "name"]);
  assert.deepEqual(Object.keys(p.args.properties), p.args.required);
  assert.deepEqual(p.args.properties.name, { type: "string", pattern: "^[A-Za-z][A-Za-z0-9_]{0,30}$" });
  assert.deepEqual(p.fields, ["name"]);
  assert.deepEqual(p.metadata, metadata);
  assert.deepEqual(p.preflights, t.preflights);
  assert.deepEqual(p.consumes, {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list", "files.drive.root.byName.get"],
      parents: ["driveId"] },
  });
  assert.deepEqual(JSON.parse(get.preconditions), { consumes: p.consumes, maxSheets: 32, complete: true });
  assert.deepEqual(JSON.parse(t.projection), ["id", "name", "position", "visibility"]);
  assert.equal(get.projection, t.projection);
  return { topic: "Excel", effect: "create", sourceId: primary,
    checks: [{ sourceId: lookup, scope, documentation: "workbook-list-worksheets", paging: "page" }] };
}
