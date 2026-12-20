import { eventReadContracts, reads } from "../../../packages/graph/src/reads/meetings.ts";
import { eventRoleOps } from "../../../packages/graph/src/event-roles.ts";
import { changes as meetingChanges, heldChanges } from "../../../packages/graph/src/changes/meetings.ts";
import type { Area, Family, Rule, Source } from "../families.ts";
import type { Resolution, SiblingProof } from "../resolution.ts";

// Meetings keeps five sources of meeting data apart:
// - online meetings, whether scheduled from a calendar event or created standalone through the
//   onlineMeetings API (standalone meetings have no recordings or transcripts through Graph)
// - ad hoc calls, which are unscheduled calls and not online meetings
// - call records, which are tenant telemetry
// - engagement conversations, which hold town hall Q&A
// - virtual events (webinars and town halls) with their presenters, registrations and sessions
// Privacy: recordings, transcripts, AI insights, attendance and registrations capture speech,
// identities, email addresses and join times of other people. Delegated recording content is
// available only to the organizer. Recordings and transcripts remain separate choices.
// Lifecycle: publish, cancel, registration and presenter changes affect other people and stay
// distinct from ordinary edits. Families never grant access. Rows without pinned documentation
// stay in review, and exclusions cite a pinned page whose delegated column is unsupported.

type Base = { task: string; target: string; effect: string };
type Located = { owner: string; root: string; rest: string; method: string };
type Exclusion = { slug: string; reason: string };
type Decide = (at: Located, row: Source) => (Base & { note?: string; exclude?: Exclusion }) | undefined;

const roots: readonly (readonly [string, RegExp, string])[] = [
  ["me", /^\/me(?=\/)/, "signed-in user's"],
  ["user", /^\/users\/\{[^}]*\}(?=\/)/, "specified user's"],
  ["copilot", /^\/copilot\/users\/\{[^}]*\}(?=\/)/, "specified user's Copilot"],
  ["communications", /^\/communications(?=\/)/, "communications service"],
  ["app", /^\/app(?=\/)/, "calling application's"],
  ["solutions", /^\/solutions(?=\/)/, "organization"],
];

function locate(row: Source): Located | undefined {
  if (row.path === null || row.method === null) return;
  for (const [root, prefix, owner] of roots) {
    const found = prefix.exec(row.path);
    if (found) {
      const rest = row.path.slice(found[0].length).replace(/\{[^}]*\}/g, "{}").replace(/\/$/, "");
      return { owner, root, rest, method: row.method };
    }
  }
}

// [plural, singular]; equal entries are single-valued navigation properties.
const nouns: Record<string, readonly [string, string]> = {
  onlineMeetings: ["online meetings", "online meeting"], adhocCalls: ["ad hoc calls", "ad hoc call"],
  recordings: ["recordings", "recording"], transcripts: ["transcripts", "transcript"],
  attendanceReports: ["attendance reports", "attendance report"], attendanceRecords: ["attendance records", "attendance record"],
  meetingAttendanceReport: ["legacy attendance report", "legacy attendance report"],
  attendeeReport: ["live event attendee report", "live event attendee report"],
  recording: ["live event recording", "live event recording"],
  alternativeRecording: ["live event alternative recording", "live event alternative recording"],
  broadcastRecording: ["live event broadcast recording", "live event broadcast recording"],
  aiInsights: ["AI insights", "AI insight"], registration: ["meeting registration", "meeting registration"],
  customQuestions: ["registration questions", "registration question"], registrants: ["registrants", "registrant"],
  virtualAppointment: ["virtual appointment", "virtual appointment"],
  callRecords: ["call records", "call record"], sessions: ["sessions", "session"], segments: ["segments", "segment"],
  participants_v2: ["participants", "participant"], organizer_v2: ["organizer", "organizer"],
  getDirectRoutingCalls: ["direct routing call log", "direct routing call log"],
  getPstnCalls: ["PSTN call log", "PSTN call log"], getSmsLog: ["SMS log", "SMS log"],
  getPstnBlockedUsersLog: ["PSTN blocked users log", "PSTN blocked users log"],
  getPstnOnlineMeetingDialoutReport: ["PSTN meeting dial-out report", "PSTN meeting dial-out report"],
  onlineMeetingConversations: ["engagement conversations", "engagement conversation"],
  messages: ["messages", "message"], replies: ["replies", "reply"], reactions: ["reactions", "reaction"],
  conversation: ["parent conversation", "parent conversation"], replyTo: ["replied-to message", "replied-to message"],
  starter: ["starter message", "starter message"], onlineMeeting: ["linked online meeting", "linked online meeting"],
  virtualEvents: ["virtual events root", "virtual events root"], events: ["virtual events", "virtual event"],
  webinars: ["webinars", "webinar"], townhalls: ["town halls", "town hall"], presenters: ["presenters", "presenter"],
  registrationConfiguration: ["registration configuration", "registration configuration"],
  questions: ["registration questions", "registration question"], registrations: ["registrations", "registration"],
};

const basicEffects: Record<string, string> = { GET: "read", POST: "create", PATCH: "update", PUT: "replace", DELETE: "delete" };

function leaf(rest: string) {
  const parts = rest.split("/").filter(part => part && part !== "microsoft.graph.meetingRegistration");
  const last = parts.at(-1) ?? "";
  const count = last === "$count";
  const delta = /^delta(\(\))?$/.test(last);
  const named = (count || delta ? parts.slice(0, -1) : parts).filter(part => part !== "{}");
  const segment = named.at(-1) ?? "";
  const name = segment.replace(/\(.*$/, "").replace(/^microsoft\.graph\.callRecords\./, "");
  const item = (count || delta ? parts.at(-2) : last) === "{}" || /\(.*=/.test(segment);
  const parent = nouns[named.at(-2) ?? ""]?.[1];
  const media = parent && name === "content" ? parent + " content" : parent && name === "metadataContent" ? parent + " metadata" : undefined;
  const pair: readonly [string, string] | undefined = media ? [media, media] : nouns[name];
  return pair && { name, item, count, delta, plural: pair[0], singular: pair[1] };
}

// Generic CRUD naming for a navigation path. Overrides map "METHOD segment" to [task, effect].
function crud(at: Located, container: string, overrides: Record<string, readonly [string, string]> = {}): Base | undefined {
  const part = leaf(at.rest);
  const basic = basicEffects[at.method];
  if (!part || !basic) return;
  const single = part.plural === part.singular;
  const noun = at.method !== "GET" || part.item || single ? part.singular : part.plural;
  const verbs: Record<string, string> = {
    GET: part.count ? "count" : part.delta ? "track changes to" : part.item || single ? "get" : "list",
    POST: "create", PATCH: "update", PUT: "replace", DELETE: "delete",
  };
  const special = overrides[at.method + " " + part.name];
  if (special) return { task: special[0], target: target(at, container), effect: special[1] };
  // Downloads of recorded speech or video keep a distinct task and a more sensitive effect.
  const download = at.method === "GET" && /^(content|metadataContent)$/.test(part.name);
  return { task: (download ? "download" : verbs[at.method]) + " " + (part.count || part.delta ? part.plural : noun),
    target: target(at, container), effect: download ? "read recorded content" : basic };
}

function target(at: Located, container: string) {
  const variant = at.rest.includes("(joinWebUrl=") ? " by join URL"
    : at.rest.includes("(email=") ? " by registrant email" : at.rest.includes("(userId=") ? " by registrant user ID" : "";
  return at.owner + " " + container + variant;
}

const eventKind = (rest: string) => rest.startsWith("/virtualEvents/townhalls") ? "town hall"
  : rest.startsWith("/virtualEvents/webinars") ? "webinar" : "virtual event";
const sourceKind = (rest: string) => rest.startsWith("/adhocCalls") ? "ad hoc call" : "online meeting";
const appOnly = "pinned permissions table lists delegated access as not supported";
const retiredRegistration = /^(meetingregistration-(get|update|delete|post|post-registrants|list-registrants)|externalmeetingregistration-(get|post|delete)|externalmeetingregistrant-(list|post|delete)|meetingregistrant-delete)$/;
const draftNote = "no pinned documentation for this exact operation";
const kindNote = (row: Source) => row.kind === "documentation" ? "documented request has no exact pinned OpenAPI operation" : draftNote;

const decisions: readonly (readonly [string, Decide])[] = [
  ["online-meetings", at => {
    if (at.root === "copilot" || !/^\/onlineMeetings(\/\$count|\/\{\}|\(joinWebUrl='\{\}'\))?$/.test(at.rest)) return;
    const base = crud(at, "online meetings");
    if (!base) return;
    if (at.method === "GET" && at.rest === "/onlineMeetings" && (at.root === "communications" || at.root === "app"))
      return { ...base, task: "find online meeting by video teleconference ID",
        exclude: { slug: "onlinemeeting-get", reason: "request-specific footnote on a shared page: video teleconference ID lookup supports only an application token" } };
    if (at.method === "POST") return { ...base, task: "create standalone online meeting",
      note: "standalone meetings are not on a calendar; recording and transcript APIs exclude them" };
    return { ...base, note: "organizer and invited attendee tokens can read a meeting; writes are organizer-only" };
  }],
  ["create-or-get-meeting", at => at.rest === "/onlineMeetings/createOrGet"
    ? { task: "create or get online meeting by external ID", target: target(at, "online meetings"), effect: "create or reuse",
      note: "idempotent by external ID; creates a standalone meeting" } : undefined],
  ["organizer-wide-media", at => {
    const found = /^\/(onlineMeetings|adhocCalls)\/getAll(Recordings|Transcripts)\(.*?\)(\/delta)?$/.exec(at.rest);
    if (!found || at.method !== "GET") return;
    const meetings = found[1] === "onlineMeetings";
    const media = found[2] === "Recordings" ? "recording" : "transcript";
    const slug = found[3] ? "call" + media + "-delta" : (meetings ? "onlinemeeting" : "adhoccall") + "-getall" + media + "s";
    return { task: (found[3] ? "track changes to " : "list all ") + media + "s across " + (meetings ? "organized meetings" : "ad hoc calls"),
      target: target(at, meetings ? "meetings organized by a chosen user" : "ad hoc calls of a chosen user"), effect: "read recorded content",
      exclude: { slug, reason: "tenant-wide " + media + " export; " + appOnly } };
  }],
  ["meeting-media", at => {
    const found = /^\/(onlineMeetings|adhocCalls)\/\{\}\/(recordings|transcripts)(\/\$count|\/delta\(\)|\/\{\}(\/(content|metadataContent))?)?$/.exec(at.rest);
    if (!found) return;
    const base = crud(at, sourceKind(at.rest) + " " + found[2]);
    return base && { ...base, note: found[1] === "adhocCalls"
      ? "shared page with meetings; ad hoc call media uses separate call recording and transcript permissions"
      : "delegated content download is organizer-only; standalone meetings have no media through this API" +
        (found[2] === "transcripts" ? "; a tenant administrator can turn off transcript access" : "") };
  }],
  ["live-event-media", at => {
    if (!/^(\/onlineMeetingConversations\/\{\}\/onlineMeeting|\/onlineMeetings\/\{\})\/(recording|alternativeRecording|broadcastRecording|attendeeReport)$/.test(at.rest)) return;
    const base = crud(at, at.rest.startsWith("/onlineMeetingConversations") ? "engagement conversation meeting" : "online meeting live event");
    return base && { ...base, note: "Teams live event streams and reports; pinned docs mark these deprecated" };
  }],
  ["meeting-attendance", at => {
    if (!/^\/onlineMeetings\/\{\}\/(attendanceReports(\/\$count|\/\{\}(\/attendanceRecords(\/\$count|\/\{\})?)?)?|meetingAttendanceReport(\/attendanceRecords(\/\$count|\/\{\})?)?)$/.test(at.rest)) return;
    const base = crud(at, "online meeting attendance");
    return base && { ...base, note: "shared page with virtual events; identifies attendees with email addresses, roles and join or leave times" };
  }],
  ["meeting-ai-insights", at => {
    if (!/^\/onlineMeetings\/\{\}\/aiInsights(\/\$count|\/\{\})?$/.test(at.rest)) return;
    const base = crud(at, "meeting AI insights");
    return base && { ...base, note: "Copilot-generated notes and action items from meeting speech; license dependent" };
  }],
  ["copilot-meetings", at => at.root === "copilot" && /^\/onlineMeetings(\/\$count|\/\{\})?$/.test(at.rest)
    ? crud(at, "online meetings through Copilot") : undefined],
  ["meeting-registration", (at, row) => {
    if (!/^\/onlineMeetings\/\{\}\/registration(\/(customQuestions|registrants)(\/\$count|\/\{\})?)?$/.test(at.rest.replace("/microsoft.graph.meetingRegistration", ""))) return;
    const base = crud(at, "online meeting registration", {
      "POST registrants": ["register meeting attendee", "register attendee"],
      "DELETE registrants": ["remove meeting registrant", "remove registrant"] });
    if (!base) return;
    // The whole meeting registration resource is retired. Cite the row's own retired page when it has one.
    const pages = row.kind === "operation" ? row.documentation : [row.documentation];
    const slug = pages.find(page => retiredRegistration.test(page)) ?? "meetingregistration-get";
    return { ...base, exclude: { slug,
      reason: "retired: the pinned meeting registration pages state the API stopped returning data on December 12, 2024" } };
  }],
  ["virtual-appointments", at => {
    const found = /^\/onlineMeetings(\/\{\}|\(joinWebUrl='\{\}'\))\/(getVirtualAppointmentJoinWebUrl(\(\))?|sendVirtualAppointmentSms|sendVirtualAppointmentReminderSms|virtualAppointment)$/.exec(at.rest);
    if (!found) return;
    const action = found[2] ?? "";
    const container = "virtual appointments";
    if (action.startsWith("getVirtual")) return { task: "get virtual appointment join URL", target: target(at, container), effect: "read" };
    if (action.startsWith("send")) return {
      task: action.includes("Reminder") ? "send virtual appointment reminder SMS" : "send virtual appointment confirmation SMS",
      target: target(at, container), effect: "send SMS to attendees", note: "texts phone numbers in the request; Teams Premium" };
    const base = crud(at, container);
    const slug = "virtualappointment-" + ({ GET: "get", PUT: "put", PATCH: "update", DELETE: "delete" }[at.method] ?? "");
    return base && { ...base, exclude: { slug,
      reason: "retired: the pinned virtual appointment resource pages state it stopped returning data on June 30, 2023" } };
  }],
  ["ad-hoc-calls", at => /^\/adhocCalls(\/\$count|\/\{\})?$/.test(at.rest)
    ? crud(at, "ad hoc calls") : undefined],
  ["call-records", at => {
    if (at.root !== "communications" || !/^\/callRecords(\/|$)/.test(at.rest)) return;
    const base = crud(at, "tenant call records");
    if (!base) return;
    if (at.method !== "GET") return { ...base, note: "generated write on application-only call telemetry" };
    const name = leaf(at.rest)?.name ?? "";
    const slug = name.startsWith("get") ? "callrecords-callrecord-" + name.toLowerCase()
      : name === "sessions" || name === "participants_v2" ? "callrecords-callrecord-list-" + name.toLowerCase()
      : at.rest === "/callRecords" ? "callrecords-cloudcommunications-list-callrecords" : "callrecords-callrecord-get";
    return { ...base, exclude: { slug, reason: "tenant call telemetry; " + appOnly } };
  }],
  ["meeting-conversations", (at, row) => {
    if (!/^\/onlineMeetingConversations(\/|$)/.test(at.rest) || /\/onlineMeeting\/./.test(at.rest)) return;
    const base = crud(at, "town hall engagement conversations", {
      "POST messages": ["post conversation message", "post message"], "POST replies": ["reply to conversation message", "post reply"],
      "POST reactions": ["react to conversation message", "add reaction"], "DELETE reactions": ["remove reaction", "remove reaction"] });
    if (!base) return;
    if (row.version === "v1.0" && at.method === "GET" && at.rest === "/onlineMeetingConversations/{}/messages/{}/reactions")
      return { ...base, exclude: { slug: "engagementconversationdiscussionmessage-list-reactions",
        reason: "v1.0 delegated permissions are listed as not available; application only" } };
    return { ...base, note: "Q&A posts are visible to event participants" };
  }],
  ["virtual-events-root", at => at.rest === "/virtualEvents" ? crud(at, "virtual events root") : undefined],
  ["virtual-events", at => {
    if (!/^\/virtualEvents\/(events|webinars|townhalls)(\/\$count|\/\{\})?$/.test(at.rest)) return;
    const base = crud(at, eventKind(at.rest) + "s");
    if (!base) return;
    if (at.root === "solutions" && at.method === "GET" && /^\/virtualEvents\/(webinars|townhalls)$/.test(at.rest))
      return { ...base, task: "list all " + eventKind(at.rest) + "s in organization",
        exclude: { slug: "virtualeventsroot-list-" + leaf(at.rest)?.name, reason: "organization-wide listing; " + appOnly } };
    return at.method === "PATCH" && at.root === "solutions" ? { ...base, note: "only the organizer and co-organizer can change the event" } : base;
  }],
  ["virtual-event-role-lookup", at => {
    const found = /^\/virtualEvents\/(webinars|townhalls)\/getByUser(IdAnd)?Role\(/.exec(at.rest);
    if (!found || at.method !== "GET") return;
    const kind = eventKind(at.rest);
    const base = { task: "find " + kind + "s by " + (found[2] ? "chosen" : "signed-in") + " user's role",
      target: at.owner + " " + kind + "s where " + (found[2] ? "a chosen user" : "the signed-in user") + " holds a role", effect: "read" };
    return found[2] && found[1] === "townhalls"
      ? { ...base, exclude: { slug: "virtualeventtownhall-getbyuseridandrole", reason: "lookup for another user's role; " + appOnly } } : base;
  }],
  ["virtual-event-lifecycle", at => {
    const found = /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/(cancel|publish|setExternalEventInformation)$/.exec(at.rest);
    if (!found || at.method !== "POST") return;
    const kind = eventKind(at.rest);
    const [task, effect] = found[2] === "cancel" ? ["cancel " + kind, "cancel event for attendees"]
      : found[2] === "publish" ? ["publish " + kind, "publish event to attendees"] : ["set external event information for " + kind, "link external event"];
    return { task, target: target(at, kind + "s"), effect,
      note: found[1] === "events" ? "generic event path; pinned docs cover webinar and town hall paths"
        : found[2] === "setExternalEventInformation" ? "organizer lifecycle action" : "only the organizer can " + found[2] + " the event" };
  }],
  ["virtual-event-presenters", at => /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/presenters(\/\$count|\/\{\})?$/.test(at.rest)
    ? crud(at, eventKind(at.rest) + " presenters", {
      "POST presenters": ["add presenter", "add presenter role"], "DELETE presenters": ["remove presenter", "remove presenter role"] })
    : undefined],
  ["virtual-event-presenter-sessions", at => /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/presenters\/\{\}\/sessions(\/\$count|\/\{\}|\(joinWebUrl='\{\}'\))?$/.test(at.rest)
    ? crud(at, eventKind(at.rest) + " presenter sessions") : undefined],
  ["virtual-event-sessions", at => /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/sessions(\/\$count|\/\{\}|\(joinWebUrl='\{\}'\))?$/.test(at.rest)
    ? crud(at, eventKind(at.rest) + " sessions") : undefined],
  ["virtual-event-session-attendance", at => {
    if (!/^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/sessions\/\{\}\/attendanceReports(\/\$count|\/\{\}(\/attendanceRecords(\/\$count|\/\{\})?)?)?$/.test(at.rest)) return;
    const base = crud(at, eventKind(at.rest) + " session attendance");
    return base && { ...base, note: "only the organizer or co-organizer can read; identifies attendees with email addresses and join or leave times" };
  }],
  ["virtual-event-session-roster", at => /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/sessions\/\{\}\/(presenters|registrations)(\/\$count|\/\{\}|\((email|userId)='\{\}'\))?$/.test(at.rest)
    ? crud(at, eventKind(at.rest) + " session " + (at.rest.includes("/presenters") ? "presenters" : "registrations")) : undefined],
  ["virtual-event-registration-settings", at => /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/registrationConfiguration(\/questions(\/\$count|\/\{\})?)?$/.test(at.rest)
    ? crud(at, eventKind(at.rest) + " registration settings") : undefined],
  ["virtual-event-registrations", at => {
    const found = /^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/registrations(\/\$count|\/\{\}|\((email|userId)='\{\}'\))?(\/cancel)?$/.exec(at.rest);
    if (!found) return;
    const container = eventKind(at.rest) + " registrations";
    if (found[4]) return at.method === "POST"
      ? { task: "cancel registration", target: target(at, container), effect: "cancel registration", note: "removes a registrant's seat" } : undefined;
    const base = crud(at, container, {
      "POST registrations": ["register participant", "register participant"], "DELETE registrations": ["delete registration", "delete registration"] });
    if (!base) return;
    if (at.root === "solutions" && at.method === "GET" && at.rest.endsWith("/registrations"))
      return { ...base, task: "list all registrations of " + eventKind(at.rest),
        exclude: { slug: "virtualeventregistration-list", reason: "registrant listing; " + appOnly } };
    return { ...base, note: "registrations hold names, email addresses and answers of other people" };
  }],
  ["virtual-event-registration-sessions", at => {
    if (!/^\/virtualEvents\/(events|webinars|townhalls)\/\{\}\/registrations\/\{\}\/sessions(\/\$count|\/\{\}|\(joinWebUrl='\{\}'\))?$/.test(at.rest)) return;
    const base = crud(at, eventKind(at.rest) + " registration sessions");
    return base && at.method === "GET" && at.rest.endsWith("/sessions")
      ? { ...base, exclude: { slug: "virtualeventregistration-list-sessions", reason: "registrant session lookup; " + appOnly } } : base;
  }],
];

function evidence(row: Source, slug: string) {
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  return pages.includes(slug) ? slug
    : "https://learn.microsoft.com/en-us/graph/api/" + slug + "?view=" + (row.version === "beta" ? "graph-rest-beta" : "graph-rest-1.0");
}

function rule(id: string, decide: Decide): Rule {
  return { id, classify(row) {
    if (row.topic !== area.topic) return;
    const at = locate(row);
    const found = at && decide(at, row);
    if (!found) return;
    const { note, exclude, ...base } = found;
    if (exclude) return { ...base, status: "excluded", reason: exclude.reason, evidence: evidence(row, exclude.slug) };
    const documented = row.kind === "operation" && row.documentation.length > 0;
    const family: Family = documented ? { ...base } : { ...base, status: "review", reason: kindNote(row) + (note ? "; " + note : "") };
    if (documented && note) family.reason = note;
    return family;
  } };
}

export const area: Area = { topic: "Meetings", rules: decisions.map(([id, decide]) => rule(id, decide)) };

// Each own-meeting read selects its v1.0 source. The beta row of the same path is an alternate only
// where the pinned beta page documents the same request, scope, query support and projected properties.
// The beta page omits the join meeting ID filter, and transcript content is reviewed for v1.0 only,
// so those beta rows stay pending.
const betaUndocumented = new Set(["meetings.online.find", "meetings.transcripts.content"]);
function candidate(transport: (typeof reads)[number]["transport"], path = transport.path) {
  const { id: transportId, method, scope, documentation, target, effect, authority, projection, paging, preconditions } = transport;
  return { transportId, method, path, scope, documentation, target, effect, authority, projection, paging, preconditions };
}
const routine = (contracts: typeof reads) => contracts.filter(({ transport }) => !eventRoleOps.has(transport.id)).flatMap(({ transport }): Resolution[] => {
  const selected: Resolution = { ...candidate(transport), kind: "selected", version: "v1.0", sourceId: "v1.0:" + transport.operationId,
    reason: "Exact documented delegated route with the reviewed projection" };
  return betaUndocumented.has(transport.id) ? [selected] : [selected,
    { ...candidate(transport), kind: "alternate", version: "beta", sourceId: "beta:" + transport.operationId,
      reason: "Same path, page, scope, query support and projected properties in beta" }];
});
// One documented role lookup per event kind, closed to its two documented roles. The organizer
// right is primary and the co-organizer right is its sibling; the source keeps the {role} slot.
// Beta role lookups stay pending: sibling proofs exist only for v1.0 selections.
const roleLookups = (["webinars", "townhalls"] as const).map((kind): Resolution => {
  const find = (role: string) => eventReadContracts.find(({ transport }) => transport.id === "meetings." + kind + "." + role)?.transport;
  const organizer = find("organizer");
  const coOrganizer = find("coOrganizer");
  if (!organizer || !coOrganizer) throw new Error("missing role lookup");
  const template = "/solutions/virtualEvents/" + kind + "/getByUserRole(role='{role}')";
  const sourceId = "v1.0:solutions.virtualEvents." + kind + ".getByUserRole";
  const sibling: SiblingProof = { ...candidate(coOrganizer, template), kind: "selected", version: "v1.0", sourceId,
    reason: "Documented coOrganizer role value pinned in the closed path" };
  return { ...candidate(organizer, template), kind: "selected", version: "v1.0", sourceId, siblings: [sibling],
    reason: "Documented organizer role value pinned in the closed path; delegated access only" };
});
// Event evidence is independent of the pinned release selection.
export const eventResolutions: readonly Resolution[] = [...routine(eventReadContracts), ...roleLookups];


// These change proofs support evidence review independently of release approvals.
function changeProof(op: string, familyEffect: string, reason: string): Resolution {
  const contract = [...meetingChanges, ...heldChanges].find(c => c.operation.op === op);
  if (!contract) throw new Error("missing meeting change " + op);
  const t = contract.transport;
  const preflights = contract.preflights.map(read => ({ ...read, sourceId: read.version + ":" + read.operationId, transportId: read.id,
    reason: "Bind the meeting, its current options and the signed-in organizer to the approval." }));
  return { ...t, sourceId: t.version + ":" + t.operationId, transportId: t.id, kind: "selected", familyEffect, reason, preflights };
}
export const changeResolutions: readonly Resolution[] = [
  changeProof("meetings.online.create", "create",
    "Create one standalone meeting with a subject and UTC times only. No calendar event, attendees or invitations."),
  changeProof("meetings.online.options", "update",
    "Change recording, transcription or presenter options of a verified meeting you organize. Schedule and attendees are unchanged."),
];

export const resolutions: readonly Resolution[] = [...routine(reads), ...eventResolutions, ...changeResolutions];
// Held proof for the unregistered createOrGet change. Offline evidence only.
export const heldChangeResolutions: readonly Resolution[] = [
  changeProof("meetings.online.createOrGet", "create or reuse",
    "Create one standalone meeting for a chosen external ID, or return the existing one unchanged. No calendar event, attendees or invitations."),
];
