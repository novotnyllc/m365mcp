import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = Object.freeze([
  defineChange({ excelAction: "comment" }), defineChange({ excelAction: "addWorksheet" }),
]);
