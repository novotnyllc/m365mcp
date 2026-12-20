import { defineChange, type ChangeContract } from "../change.ts";

// Build-only until the shared registry and localized approval copy include them.
export const changes: readonly ChangeContract[] = [
  defineChange({ meetingAction: "create" }),
  defineChange({ meetingAction: "options" }),
];
