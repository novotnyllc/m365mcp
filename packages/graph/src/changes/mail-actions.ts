import { defineChange } from "../change.ts";

// Offline review only. Registration is a separate decision.
export const actions = [
  defineChange({ mailAction: "mail.recall" }),
  defineChange({ mailAction: "mail.unsubscribe" }),
  defineChange({ mailAction: "mail.folders.markRead" }),
] as const;
