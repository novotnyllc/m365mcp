import assert from "node:assert/strict";
import test from "node:test";
import { createRootWorkbook } from "@m365mcp/graph/src/changes/documents-xlsx.ts";
import { evidenceChanges, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { documentApproval, documentField } from "../src/approval-documents.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { release } from "../src/release-selection.ts";

test("workbook creation has localized review fields but no release authority", () => {
  const { operation } = createRootWorkbook;
  assert.ok(evidenceChanges.includes(createRootWorkbook));
  assert.ok(!extraChanges.some(c => c.right.id === operation.op));
  assert.ok(!release.rights.some(r => r.id === operation.op));
  assert.throws(() => approvedChange(createRootWorkbook));
  const review = documentApproval(createRootWorkbook);
  assert.equal(review.scope, "shared");
  assert.deepEqual(review.submitLabel, operation.label);
  const cells = { label: "Data cells", value: 'Data!A1 = "7"\nData!B1 = 7' };
  for (const locale of ["en", "es", "ja"]) {
    const field = documentField(cells, locale);
    assert.notEqual(field.label, cells.label);
    assert.equal(field.value, cells.value);
  }
  for (const op of ["files.xlsx.create", "files.xlsx.replace", "files.xlsx.replaceInRoot"]) {
    assert.throws(() => documentApproval({ ...createRootWorkbook, operation: { ...operation, op } }));
  }
});
