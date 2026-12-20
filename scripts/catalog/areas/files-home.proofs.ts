import { createRootWorkbook } from "../../../packages/graph/src/changes/documents-xlsx.ts";
import { extraChanges } from "../../../packages/graph/src/registry.ts";
import { homeChanges } from "../../../packages/graph/src/changes/documents.ts";
import { trustedChanges, type PreflightProof, type Resolution, type SiblingProof } from "../resolution.ts";
import { documentSiblings } from "../resolution-documents.ts";

// Only creation includes XLSX. Every format needs its own exact right.
const workbook = "files.xlsx.createInRoot";
if (extraChanges.find(c => c.transport.id === workbook) !== createRootWorkbook) throw new Error("unreviewed workbook creation");
const entries = trustedChanges([...homeChanges, createRootWorkbook], []);

function entry(id: string) {
  const found = entries.find(item => item.id === id);
  if (!found) throw new Error("missing home change " + id);
  return found;
}

function preflightsOf(item: ReturnType<typeof entry>): readonly PreflightProof[] {
  return item.preflights.map((read, index) => ({
    ...read, transportId: read.id, consumer: read.consumer,
    sourceId: index === 0 ? read.operationId : read.version + ":" + read.operationId,
    reason: index === 0 ? "Verify the authenticated own business root before any home write." : "Bind the item or stream state for this home write.",
  }));
}

function proofOf(id: string, sourceId: string, kind: "selected" | "omission", reason: string): SiblingProof {
  const item = entry(id);
  const path = kind === "omission" ? "/drives/{}/items/{}:/{}:/content" : item.path;
  return { ...item, path, kind, sourceId, transportId: item.id, reason, familyEffect: "overwrite", preflights: preflightsOf(item) };
}

const create = "v1.0:api/driveitem-put-content.md#PUT /drives/{}/items/{}:/{}:/content";
const replace = "v1.0:drives.UpdateItemsContent";

const createPrimary: Resolution = { ...proofOf("files.text.createInRoot", create, "omission", "Create a plain text file under the verified own business root, with DOCX and PPTX siblings on the same reviewed PUT route."), sourceId: create, siblings: [
  proofOf("files.docx.createInRoot", create, "omission", "Create a DOCX file under the verified own business root on the same reviewed PUT route."),
  proofOf("files.pptx.createInRoot", create, "omission", "Create a PPTX file under the verified own business root on the same reviewed PUT route."),
  proofOf(workbook, create, "omission",
    "Upload literal cells under the verified own business root with conflictBehavior=fail and exact saved-byte verification."),
] };

const replacePrimary: Resolution = { ...proofOf("files.text.replaceInRoot", replace, "selected", "Replace a plain text file under the verified own business root, with DOCX and PPTX siblings on the same reviewed content route."), sourceId: replace, siblings: [
  proofOf("files.docx.replaceInRoot", replace, "selected", "Replace a DOCX file under the verified own business root on the same reviewed content route."),
  proofOf("files.pptx.replaceInRoot", replace, "selected", "Replace a PPTX file under the verified own business root on the same reviewed content route."),
] };

// Self-check with the shared document rules, so a drift fails at load.
documentSiblings(createPrimary, createPrimary.siblings ?? []);
documentSiblings(replacePrimary, replacePrimary.siblings ?? []);

export const homeResolutions: readonly Resolution[] = Object.freeze([createPrimary, replacePrimary]);
