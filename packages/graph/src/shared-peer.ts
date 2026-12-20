import type { ReadSpec } from "./contracts.ts";
import { sharedCalendar } from "./shared-calendar.ts";
import { memberHelper, validateLookup } from "./shared-mail.ts";
import { sharedPeople } from "./shared-people.ts";

export type Workload = "calendar" | "people";
const members = {
  calendar: { lookup: "calendar.shared.lookup", kind: "calendar.sharedPeer", parent: "calendar.shared.primary" },
  people: { lookup: "people.directory.member", kind: "people.member", parent: "people.shared.folder" },
} as const;
const kinds = new Set(["calendar.sharedPeer", "calendar.sharedPrimary", "calendar.sharedEvent",
  "people.member", "people.sharedFolder", "people.sharedContact"]);

function requireSpec(ok: unknown): asserts ok {
  if (!ok) throw new Error("Invalid shared resource contract");
}

type Row = Record<string, unknown>;
type Adapter = {
  select?: readonly string[];
  helpers?: readonly unknown[];
  probe?(args: Row, mail: string, get: (url: string) => Promise<Row>): Promise<string>;
  check?(data: Row, args: Row, mail: string): void;
};

// Workload-specific references stay separate even when both lookups use
// the same directory permission. No user-controlled URL enters a probe.
export function sharedPolicy(spec: ReadSpec, bound: Set<string>) {
  if (!("sharedMember" in spec || "sharedResource" in spec)) {
    const reserved = (kind: string) => kinds.has(kind) || kind.startsWith("people.colleague.");
    requireSpec(!reserved(spec.produces?.kind ?? "") &&
      !Object.values(spec.consumes ?? {}).some(rule => reserved(rule.kind)) &&
      !/^people\.(?:shared|colleague)\./.test(spec.op) && spec.op !== members.people.lookup &&
      !/^calendar\.shared\.(?:lookup|primary|events?|view|instances)$/.test(spec.op) &&
      ((spec.method === "GET" ? spec.ownPeople || spec.ownCalendar : spec.ownAvailability) || !/^\/users\/[^/]+\/(?:calendar|events|contactFolders|contacts|manager|directReports|photo|profile)(?:\/|$)/i.test(spec.path)));
    return;
  }
  requireSpec(spec.method === "GET" && spec.target === "users" &&
    !spec.sharedMailbox && !spec.sharedMailboxMember && (!spec.binary || spec.binary === "photo" && spec.op === "people.colleague.image") &&
    !spec.workbook && !spec.expandParent && !spec.taskData && (!spec.calendarWindow || spec.sharedResource === "calendar") &&
    spec.calendarShared === undefined && !spec.customContactFolder);
  const workload = spec.sharedMember ?? spec.sharedResource;
  requireSpec((workload === "calendar" || workload === "people") && !!spec.sharedMember !== !!spec.sharedResource);
  const { lookup, kind, parent } = members[workload];
  if (spec.sharedMember) {
    validateLookup(spec, lookup, kind);
    return;
  }
  const adapter: Adapter = workload === "calendar" ? sharedCalendar(spec) : sharedPeople(spec);
  const calendarId = workload === "calendar" && !!spec.consumes?.calendarId;
  if (calendarId) bound.add("calendarId");
  const knownFolder = spec.op === "people.shared.folder";
  const helpers = [memberHelper(spec.operationId, lookup), ...adapter.helpers ?? []];
  return { adapter, calendarId, knownFolder, lookup, parent, helpers };
}
