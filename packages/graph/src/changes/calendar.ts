import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = [
  defineChange({ calendarAction: "appointment" }),
  defineChange({ calendarAction: "invite" }),
];
