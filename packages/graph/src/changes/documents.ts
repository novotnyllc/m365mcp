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
