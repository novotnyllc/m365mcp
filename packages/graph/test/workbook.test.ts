import assert from "node:assert/strict";
import test from "node:test";
import { defineRead } from "../src/contracts.ts";
import { workbookDigest } from "../src/workbook.ts";

const base = {
  op: "fixture.items", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: {},
  scope: "Files.Read", version: "v1.0", method: "GET", target: "me", path: "/me/drives",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page", fields: { id: "driveId" },
} as const;
const driveId = "b!local";
const driveItemId = "book";
const file = {
  id: driveItemId, name: "Local.xlsx", file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  parentReference: { driveId, id: "folder" }, eTag: '"version-1"',
};
const driveRule = { kind: "files.drive", from: ["files.drives.list"] } as const;
const children = {
  ...base, op: "files.drive.root.children.list", path: "/drives/{drive-id}/root/children", target: "drives",
  args: { driveId: "driveId" }, ids: { "drive-id": "driveId" }, example: { driveId }, fields: { id: "driveItemId" },
  consumes: { driveId: driveRule }, produces: { field: "id", kind: "files.driveItem" },
  matchArgs: { "parentReference.driveId": "driveId" }, localItem: true, workbookEvidence: true,
} as const;

test("only local versioned xlsx files receive a location-bound snapshot", () => {
  const digest = workbookDigest(file);
  assert.ok(digest);
  assert.equal(digest.length, 43);
  for (const bad of [{ id: "" }, { remoteItem: {} }, { folder: {} }, { file: { mimeType: "text/plain" } },
    { name: "book.xls" }, { name: "book.xlsx.exe" }, { name: "sub/book.xlsx" }, { eTag: null }, { eTag: "" },
    { parentReference: { driveId } }]) assert.equal(workbookDigest({ ...file, ...bad }), undefined);
  for (const change of [{ id: "other" }, { eTag: "version2" }, { name: "renamed.xlsx" },
    { parentReference: { driveId: "b!other", id: "folder" } }, { parentReference: { driveId, id: "other" } }]) {
    assert.notEqual(workbookDigest({ ...file, ...change }), digest);
  }
  const step = defineRead(children).plan({ driveId });
  assert.equal(step.url.searchParams.get("$select"), "id,parentReference,remoteItem,name,file,folder,eTag");
  assert.deepEqual(step.project(file), { id: driveItemId });
  assert.throws(() => defineRead({ ...children, localItem: undefined }));
  assert.throws(() => defineRead({ ...children, fields: { id: "driveItemId", eTag: "string" } }));
});
