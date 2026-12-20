import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = [
  defineChange({ notesAction: "createPage" }),
  defineChange({ notesAction: "appendPage" }),
];
