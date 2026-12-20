import { defineChange } from "../change.ts";

export const plannerChanges = Object.freeze([
  defineChange({ plannerAction: "moveBucket" }),
  defineChange({ plannerAction: "moveInBucket" }),
  defineChange({ plannerAction: "moveInProgress" }),
  defineChange({ plannerAction: "moveUnassigned" }),
  defineChange({ plannerAction: "checkStep" }),
]);
