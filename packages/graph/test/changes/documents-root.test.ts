import assert from "node:assert/strict";
import test from "node:test";
import { fileEvidence, fileRealm, rootEvidence } from "../../src/file-evidence.ts";

const tid = "00000000-0000-0000-0000-000000000001";
const siteId = "00000000-0000-0000-0000-000000000002";
const webId = "00000000-0000-0000-0000-000000000003";
const listId = "00000000-0000-0000-0000-000000000004";
const driveId = "b!drive";
const ids = { tenantId: tid, siteId, webId, listId };
const root = { id: "root", root: {}, folder: {}, parentReference: { driveId }, sharepointIds: ids };

test("a business root binds its drive, root identity and realm without a file version or parent site alias", () => {
  const stamp = rootEvidence(root, tid, driveId);
  assert.ok(stamp);
  assert.equal(stamp.length, 43);
  assert.deepEqual(fileRealm(root, tid), ids);
  for (const eTag of [undefined, "", null, "unusable"]) {
    assert.equal(rootEvidence({ ...root, eTag }, tid, driveId), stamp);
  }
  assert.equal(rootEvidence({ ...root, parentReference: { driveId,
    siteId: ["example.sharepoint.com", siteId, webId].join(",") } }, tid, driveId), stamp);
  assert.notEqual(rootEvidence({ ...root, id: "other" }, tid, driveId), stamp);
  for (const key of ["siteId", "webId", "listId"]) {
    assert.notEqual(rootEvidence({ ...root, sharepointIds: { ...ids, [key]: tid } }, tid, driveId), stamp);
  }
});

test("a tagged file, a shared root, inconsistent site or missing realm cannot become a root proof", () => {
  for (const patch of [{ id: "../other" }, { root: null }, { folder: null }, { remoteItem: {} }, { shared: {} },
    { file: {}, eTag: '"version"' }, { parentReference: { driveId: "b!elsewhere" } },
    { parentReference: { driveId, id: "parent" } }, { parentReference: { driveId, shareId: "token" } },
    { parentReference: { driveId, siteId: ["example.sharepoint.com", siteId, tid].join(",") } },
    { parentReference: { driveId, siteId: "https://example.invalid" } }, { sharepointIds: { ...ids, tenantId: listId } }]) {
    assert.equal(rootEvidence({ ...root, ...patch }, tid, driveId), undefined);
  }
  for (const key of Object.keys(ids)) {
    assert.equal(rootEvidence({ ...root, sharepointIds: { ...ids, [key]: undefined } }, tid, driveId), undefined);
  }
});

test("a bare site GUID may corroborate an independent file parent but cannot establish one", () => {
  const parent = { id: root.id, driveId, siteId };
  const file = { id: "file", name: "Test.txt", parentReference: parent, sharepointIds: ids,
    file: { mimeType: "text/plain" }, eTag: '"v1"', cTag: "saved", size: 5 };
  const expected = { driveId, parentId: root.id };
  assert.ok(fileEvidence(file, tid, expected));
  assert.equal(fileEvidence(file, tid), undefined);
  assert.equal(fileEvidence(file, tid, { ...expected, parentId: "another" }), undefined);
  assert.equal(fileEvidence(file, tid, { ...expected, driveId: "b!another" }), undefined);
  assert.equal(rootEvidence({ ...root, parentReference: { driveId, siteId } }, tid, driveId), undefined);
  for (const key of Object.keys(ids)) {
    assert.equal(fileEvidence({ ...file, sharepointIds: { ...ids, [key]: null } }, tid, expected), undefined);
  }
});
