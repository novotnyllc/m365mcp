import { z } from "zod";
import { GraphError, object } from "./mail.ts";

export const smtp = z.string().max(254).regex(/^[A-Za-z0-9_+-]+(?:\.[A-Za-z0-9_+-]+)*@(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?\.)+[A-Za-z]{2,63}$/)
  .refine(address => address.indexOf("@") <= 64);
export const smtpList = z.array(smtp).min(1).max(5).refine(values =>
  new Set(values.map(value => value.toLowerCase())).size === values.length);
export const calendarChecks = ["isSharedWithMe", "canShare", "isDefaultCalendar"] as const;
export const windowDays = 31;
export const schedulePolicy = { availabilityViewInterval: 30, timeZone: "UTC", maxDays: windowDays, maxSchedules: 5 } as const;

function instant(value: unknown) {
  if (typeof value !== "string" || value.length > 29 || /\.\d{4}/.test(value)) throw new GraphError("invalid_arguments");
  const time = Date.parse(value);
  if (!Number.isFinite(time) || !/^\d{4}-/.test(new Date(time).toISOString())) throw new GraphError("invalid_arguments");
  return time;
}

// Both inputs have already passed strict ISO 8601 validation with a required offset.
export function calendarWindow(args: Record<string, unknown>) {
  const start = instant(args.startDateTime);
  const end = instant(args.endDateTime);
  if (end <= start || end - start > windowDays * 86_400_000) throw new GraphError("invalid_arguments");
  return { start, end };
}

export function scheduleQuery(args: Record<string, unknown>) {
  const { start, end } = calendarWindow(args);
  const { availabilityViewInterval, timeZone } = schedulePolicy;
  const slots = (end - start) / (availabilityViewInterval * 60_000);
  const addresses = smtpList.safeParse(args.schedules);
  if (!addresses.success || !Number.isInteger(slots)) throw new GraphError("invalid_arguments");
  const schedules = addresses.data;
  const utc = (time: number) => ({ dateTime: new Date(time).toISOString().slice(0, -1), timeZone });
  return {
    body: JSON.stringify({ schedules, startTime: utc(start), endTime: utc(end), availabilityViewInterval }),
    size: schedules.length,
    order(rows: unknown[]) {
      if (rows.length !== schedules.length) throw new GraphError("provider_error");
      return schedules.map(scheduleId => {
        const row = rows.find(candidate => object(candidate) && typeof candidate.scheduleId === "string" && smtp.safeParse(candidate.scheduleId).success &&
          candidate.scheduleId.toLowerCase() === scheduleId.toLowerCase());
        if (!object(row) || row.error != null || typeof row.availabilityView !== "string" ||
            row.availabilityView.length !== slots || !/^[0-3]+$/.test(row.availabilityView)) {
          throw new GraphError("provider_error");
        }
        return { scheduleId, availabilityView: row.availabilityView };
      });
    },
  };
}

// Only a calendar's creator can share it. A missing sharing marker alone does not prove ownership.
export function namedCalendar(row: unknown, shared: boolean) {
  if (!object(row) || calendarChecks.some(key => typeof row[key] !== "boolean")) throw new GraphError("provider_error");
  return row.isSharedWithMe === shared && row.canShare === !shared && row.isDefaultCalendar === false;
}
