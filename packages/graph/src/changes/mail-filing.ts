import { defineChange } from "../change.ts";

export const folderCategory = defineChange({ mailAction: "mail.folders.categorize" });
export const folderFlag = defineChange({ mailAction: "mail.folders.flag" });
export const categoryRule = defineChange({ mailAction: "mail.rules.createCategory" });
export const filingChanges = Object.freeze([folderCategory, folderFlag, categoryRule]);
