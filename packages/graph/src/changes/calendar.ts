import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = [
  defineChange({ calendarAction: "appointment" }),
  defineChange({ calendarAction: "invite" }),
  defineChange({ calendarAction: "rescheduleAppointment" }),
  defineChange({ calendarAction: "rescheduleMeeting" }),
  defineChange({ calendarAction: "deleteAppointment" }),
  defineChange({ calendarAction: "accept" }),
  defineChange({ calendarAction: "tentativelyAccept" }),
  defineChange({ calendarAction: "decline" }),
  defineChange({ calendarAction: "cancel" }),
];
