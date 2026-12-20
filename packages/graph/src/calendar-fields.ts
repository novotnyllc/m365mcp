const time = { dateTime: "string", timeZone: "string" } as const;
const recurrence = {
  pattern: {
    type: "string", interval: "number", daysOfWeek: { optional: ["string"] }, firstDayOfWeek: { optional: "string" },
    dayOfMonth: { optional: "number" }, month: { optional: "number" }, index: { optional: "string" },
  },
  range: {
    type: "string", startDate: "string", endDate: { optional: { nullable: "string" } }, numberOfOccurrences: { optional: "number" },
    recurrenceTimeZone: { optional: { nullable: "string" } },
  },
} as const;
const summary = {
  id: "id", subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean", isCancelled: "boolean",
} as const;
const detail = {
  ...summary, showAs: "string", responseStatus: { response: "string" }, isOrganizer: "boolean",
  isReminderOn: "boolean", reminderMinutesBeforeStart: "number", recurrence: { nullable: recurrence },
} as const;
const occurrence = { ...summary, originalStart: { optional: { nullable: "string" } } } as const;
const calendar = { id: "id", name: "string", color: "string" } as const;
const groupFields = { id: "id", name: "string" } as const;
export { time, recurrence, summary, detail, occurrence, calendar, groupFields };
