import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = [
  defineChange({ sharepointAction: "rename" }),
  defineChange({ sharepointAction: "create" }),
];
