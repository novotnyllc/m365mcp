import { z } from "zod";
import { GraphError, object } from "./mail.ts";

function requireMetric(value: unknown): asserts value {
  if (!value) throw new GraphError("provider_error");
}

const count = z.int().min(0).max(2_147_483_647);
const timestamp = z.iso.datetime({ offset: true }).max(48);

function access(row: unknown) {
  requireMetric(object(row) && row.incompleteData == null && object(row.access));
  const { actionCount, actorCount } = row.access;
  requireMetric(count.safeParse(actionCount).success && count.safeParse(actorCount).success &&
    Number(actorCount) <= Number(actionCount));
  return { access: { actionCount, actorCount } };
}

export function metricRow(action: string, row: Record<string, unknown>) {
  requireMetric(row.error == null && row.remoteItem == null && row.driveItem == null && row.listItem == null);
  switch (action) {
    case "accessCounts":
      requireMetric(row.access == null && row.incompleteData == null);
      return { allTime: access(row.allTime), lastSevenDays: access(row.lastSevenDays) };
    case "allTime": case "lastSevenDays": {
      // Stable OpenAPI returns the stat, whereas the API's allTime example
      // wraps it in the requested window. Never infer one window from another.
      requireMetric(row[action === "allTime" ? "lastSevenDays" : "allTime"] == null && row.incompleteData == null);
      if (!Object.hasOwn(row, action)) return access(row);
      requireMetric(action === "allTime" && !Object.hasOwn(row, "access"));
      return access(row.allTime);
    }
    case "driveRecorded": case "fileRecorded": {
      // beta/resources/itemactivitytimeset.md declares recordedTime as an
      // alias. It means service receipt, which can lag offline activity.
      requireMetric(object(row.times));
      const { recordedDateTime, recordedTime } = row.times;
      requireMetric(recordedDateTime === undefined || recordedTime === undefined || recordedDateTime === recordedTime);
      const value = recordedDateTime === undefined ? recordedTime : recordedDateTime;
      requireMetric(timestamp.safeParse(value).success);
      return { times: { recordedDateTime: value } };
    }
    case "driveActivity": case "fileActivity":
      requireMetric(timestamp.safeParse(row.activityDateTime).success);
      return { activityDateTime: row.activityDateTime };
    default: throw new GraphError("provider_error");
  }
}
