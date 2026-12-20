import { defineChange } from "../change.ts";

// Integration selects these by identity. The deprecated private preview
// descriptor stays available only for denial tests and review.
export const recall = defineChange({ mailAction: "mail.recall" });
export const unsubscribe = defineChange({ mailAction: "mail.unsubscribe" });
export const reviewedActions = Object.freeze([recall, unsubscribe] as const);
export const actions = Object.freeze([...reviewedActions, defineChange({ mailAction: "mail.folders.markRead" })] as const);
