import { categoryRule, folderCategory, folderFlag } from "../../../packages/graph/src/changes/mail-filing.ts";
import type { Resolution, SiblingProof } from "../resolution.ts";

function proof(change: typeof categoryRule, rule: boolean, reason: string): SiblingProof {
  const checks: Record<string, string> = {
    category: "Resolve the selected master category name before review and verify it after the write.",
    root: "Resolve the mailbox root by documented name, independent of localized display names.",
    folder: "Bind the full visible folder path, with a twelve-folder bound.",
    message: "Require the exact message, selected parent, source identity, metadata and provider ETag.",
    saved: rule ? "Verify the assigned ID, disabled state, sole action, condition and empty exceptions independently." :
      "Recheck the same message and folder, changed version and exact saved metadata after the conditional request.",
    rules: "Require a complete, contiguous rule order and a new name.",
    after: "Check that the new disabled rule was appended and existing positions and states are unchanged.",
  };
  return {
    ...change.transport, sourceId: rule ? change.transport.operationId : "v1.0:" + change.transport.operationId,
    transportId: change.transport.id, kind: rule ? "omission" : "selected",
    familyEffect: rule ? "automate future mail" : "write", reason,
    preflights: change.preflights.map(read => {
      const reason = checks[read.id.slice(change.right.id.length + 1)];
      if (!reason) throw new Error("Unknown mail filing lookup");
      const literal = read.operationId.startsWith("v1.0:api/");
      return { ...read, transportId: read.id, sourceId: literal ? read.operationId : read.version + ":" + read.operationId,
        path: literal ? read.path.replace(/\{[\w-]+\}/g, "{}") : read.path, reason };
    }),
  };
}
export const filingResolutions: readonly Resolution[] = [
  { ...proof(folderCategory, false, "Add or remove one reviewed master category. Preserve all other categories."),
    siblings: [proof(folderFlag, false, "Set or clear only an undated, incomplete follow-up flag. Never edit a schedule.")] },
  proof(categoryRule, true, "Append one disabled Inbox rule matching a subject phrase with one category action. No activation or delivery."),
];
