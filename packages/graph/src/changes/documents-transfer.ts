import { defineChange } from "../change.ts";

// Offline only. This creates a new file from the reviewed bytes. The asynchronous
// driveItem copy action and its provider-supplied monitor URL are never used.
export const copyRootText = defineChange({ documentAction: "text.copyInRoot" });
