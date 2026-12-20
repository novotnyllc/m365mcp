import { defineChange, type ChangeContract } from "../change.ts";

// Offline candidates only. A PUT by name defaults to replacement unless the
// driveItem conflict parameter is supplied. The by-ID PUT does not document
// stale If-Match rejection. Neither a check-then-write nor a second upload
// through a session URL is an acceptable substitute for a conditional PUT.
export const changes: readonly ChangeContract[] = Object.freeze([
  defineChange({ documentAction: "text.create" }),
  defineChange({ documentAction: "docx.create" }),
  defineChange({ documentAction: "pptx.create" }),
  defineChange({ documentAction: "text.replace" }),
  defineChange({ documentAction: "docx.replace" }),
  defineChange({ documentAction: "pptx.replace" }),
]);

// Only the verified root producer can supply this destination. These choices
// never consume ordinary folders or grant access to a replacement operation.
export const rootChanges: readonly ChangeContract[] = Object.freeze([
  defineChange({ documentAction: "text.createInRoot" }),
  defineChange({ documentAction: "docx.createInRoot" }),
  defineChange({ documentAction: "pptx.createInRoot" }),
]);

// The six home choices are the only candidates for release. The generic
// folder actions above remain separate and cannot supply a home reference.
export const homeChanges: readonly ChangeContract[] = Object.freeze([
  ...rootChanges,
  defineChange({ documentAction: "text.replaceInRoot" }),
  defineChange({ documentAction: "docx.replaceInRoot" }),
  defineChange({ documentAction: "pptx.replaceInRoot" }),
]);
