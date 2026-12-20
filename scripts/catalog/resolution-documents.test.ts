import { createRootWorkbook } from "../../packages/graph/src/changes/documents-xlsx.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { changes, homeChanges } from "../../packages/graph/src/changes/documents.ts";
import { trustedChanges, type SiblingProof } from "./resolution.ts";
import { documentProof, documentSiblings, documentSources } from "./resolution-documents.ts";

const entries = trustedChanges(homeChanges, []);

test("the six existing root upload contracts may use the reviewed PUT sources", () => {
  for (const t of trustedChanges(changes, [])) assert.throws(() => documentProof(t));
  for (const t of entries) {
    const action = documentProof(t);
    assert.ok(action && documentSources.has(action.sourceId));
    assert.equal(action.effect, "overwrite");
    assert.deepEqual(action.checks.map(check => check.sourceId), t.preflights.map((read, i) =>
      i === 0 ? read.operationId : read.version + ":" + read.operationId));
    for (const delta of [{ path: t.path + "/content" }, { method: "PATCH" }, { scope: "Files.ReadWrite.All" },
      { authority: "files.text.create" }, { preflights: t.preflights.slice(1) }]) {
      assert.throws(() => documentProof({ ...t, ...delta }));
    }
    const p = JSON.parse(t.preconditions);
    for (const delta of [{ homeRoot: false }, { guard: "none" }, { condition: "replace" }, { contentType: "application/json" },
      { requiresRights: [] }, { receiptRevision: "old" }, { verifySaved: { ...p.verifySaved, exactBytes: false } },
      { verifySaved: { ...p.verifySaved, repeatMetadata: false } }, { verifySaved: { ...p.verifySaved, requireCaller: false } },
      { consumes: { ...p.consumes, driveItemId: { ...p.consumes.driveItemId, from: ["files.drive.item.children.list"] } } }]) {
      assert.throws(() => documentProof({ ...t, preconditions: JSON.stringify({ ...p, ...delta }) }));
    }
  }
});

test("the two overwrite sources require distinct complete TXT, DOCX and PPTX approvals", () => {
  for (const sourceId of documentSources) {
    const create = sourceId.includes("#PUT");
    const [first, ...rest] = entries.filter(t => documentProof(t)?.sourceId === sourceId).map((t): SiblingProof => ({
      ...t, kind: create ? "omission" : "selected", sourceId, reason: "Synthetic proof", familyEffect: "overwrite",
      path: create ? "/drives/{}/items/{}:/{}:/content" : t.path, transportId: t.id,
      preflights: t.preflights.map((read, index) => ({
        ...read, transportId: read.id, sourceId: index ? read.version + ":" + read.operationId : read.operationId,
        reason: "Validate synthetic target",
      })),
    }));
    assert.ok(first);
    documentSiblings(first, rest);
    assert.throws(() => documentSiblings(first, rest.slice(1)));
    assert.throws(() => documentSiblings(first, rest.toReversed()));
    assert.throws(() => documentSiblings(first, [first, ...rest.slice(1)]));
    assert.throws(() => documentSiblings(first, rest.map(proof => ({ ...proof, authority: first.authority }))));
  }
});

test("XLSX is restricted to a separately approved literal-cell create in the business root", () => {
  const [t] = trustedChanges([createRootWorkbook], []);
  assert(t);
  const action = documentProof(t);
  assert(action?.sourceId.includes("#PUT"));
  const p = JSON.parse(t.preconditions);
  for (const change of [{ formulas: true }, { sheet: "Other" }, { origin: "B1" }, { condition: "replace" },
    { guard: "etag" }, { fields: ["name", "text"] }, { requiresRights: [] },
    { verifySaved: { ...p.verifySaved, exactBytes: false } }]) {
    assert.throws(() => documentProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  p.args.properties.rows.maxItems++;
  assert.throws(() => documentProof({ ...t, preconditions: JSON.stringify(p) }), /workbook creation/);
  const id = "files.xlsx.replaceInRoot";
  assert.throws(() => documentProof({ ...t, authority: id, id, path: "/drives/{drive-id}/items/{driveItem-id}/content",
    operationId: "drives.UpdateItemsContent" }), /workbook creation/);
});
