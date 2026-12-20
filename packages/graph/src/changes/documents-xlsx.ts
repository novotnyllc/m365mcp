import { defineChange } from "../change.ts";

// Held separately from homeChanges. No folder, live-workbook or replacement authority.
export const createRootWorkbook = defineChange({ documentAction: "xlsx.createInRoot" });
