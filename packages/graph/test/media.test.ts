import assert from "node:assert/strict";
import test from "node:test";
import { fileEvidence } from "../src/file-evidence.ts";

const tid = "00000000-0000-0000-0000-000000000001";
const siteId = "00000000-0000-0000-0000-000000000002";
const webId = "00000000-0000-0000-0000-000000000003";
const listId = "00000000-0000-0000-0000-000000000004";
const driveId = "b!drive", driveItemId = "item";
const file = {
  name: "notes.txt", file: { mimeType: "text/plain" }, size: 8, id: driveItemId, cTag: "content", eTag: "version",
  parentReference: { id: "folder", driveId }, sharepointIds: { siteId, webId, listId, tenantId: tid },
};

test("file proofs bind site, parent, tenant, content and version without retaining raw metadata", () => {
  const stamp = fileEvidence(file, tid);
  assert.equal(stamp?.kind, "text");
  assert.doesNotMatch(JSON.stringify(stamp), /folder|notes|version/);
  assert.equal(fileEvidence(file, siteId), undefined);
  for (const bad of [{ name: "recording.mp4" }, { name: "renamed.docx.txt" }, { file: { mimeType: "application/zip" } },
    { sharepointIds: { siteId, webId } }, { cTag: null }, { eTag: "" }, { package: {} }, { remoteItem: {} },
    { folder: {} }, { video: {} }, { audio: {} }, { image: {} }, { photo: {} }, { size: 0 },
    { parentReference: { ...file.parentReference, siteId: ["example.sharepoint.com", siteId, tid].join(",") } }]) {
    assert.equal(fileEvidence({ ...file, ...bad }, tid), undefined);
  }
  for (const change of [{ id: "other" }, { eTag: "changed" }, { cTag: "changed" }, { size: 10 },
    { parentReference: { id: "other", driveId } }, { sharepointIds: { ...file.sharepointIds, webId: siteId } }]) {
    assert.notEqual(fileEvidence({ ...file, ...change }, tid)?.digest, stamp?.digest);
  }
});
