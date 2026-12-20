import { defineChange, type ChangeContract } from "../change.ts";

const actions = [
  "appointment", "invite", "rescheduleAppointment", "rescheduleMeeting", "deleteAppointment",
  "accept", "tentativelyAccept", "decline", "cancel",
] as const;

export const changes: readonly ChangeContract[] = [
  ...actions.map(calendarAction => defineChange({ calendarAction })),
  ...actions.map(calendarAction => defineChange({ calendarAction, named: true })),
];

export const reminderChanges: readonly ChangeContract[] = [
  defineChange({ calendarAction: "dismissReminder" }),
  defineChange({ calendarAction: "snoozeReminder" }),
];
