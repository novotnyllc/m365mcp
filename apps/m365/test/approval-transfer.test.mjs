import assert from "node:assert/strict";
import test from "node:test";
import { copyRootText } from "@m365mcp/graph/src/changes/documents-transfer.ts";
import { extraChanges } from "@m365mcp/graph/src/registry.ts";
import { documentApproval, documentField } from "../src/approval-documents.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { release } from "../src/release-selection.ts";

test("text transfer needs a separate release decision and explicitly describes a snapshot for human review", () => {
  const { operation } = copyRootText;
  assert.ok(!extraChanges.some(change => change.right.id === operation.op));
  assert.ok(!release.rights.some(right => right.id === operation.op));
  assert.throws(() => approvedChange(copyRootText));
  const approval = documentApproval(copyRootText);
  assert.equal(approval.scope, "shared");
  assert.deepEqual(approval.submitLabel, operation.label);
  assert.match(copyRootText.guidance.consequence, /Keep the source unchanged/);
  assert.match(approval.translations.es.consequence, /conservará el original/);
  assert.match(approval.translations.ja.consequence, /元のファイルは変更しません/);
  for (const locale of ["es", "ja"]) {
    for (const label of ["Source file", "Source version SHA-256", "Copied text (JSON)", "New file"]) {
      const field = documentField({ label, value: "sample" }, locale);
      assert.notEqual(field.label, label);
      assert.equal(field.value, "sample");
    }
  }
  for (const op of ["files.text.copy", "files.docx.copyInRoot", "files.text.moveInRoot"]) {
    assert.throws(() => documentApproval({ ...copyRootText, operation: { ...operation, op } }));
  }
});
