import assert from "node:assert/strict";
import test from "node:test";
import { classify, families, review, type Source } from "../families.ts";
import { resolveSources, trustedChanges, trustedReads, type Resolution, type SiblingProof } from "../resolution.ts";
import { changes as meetingChanges, heldChanges } from "../../../packages/graph/src/changes/meetings.ts";
import { eventRoleOps } from "../../../packages/graph/src/event-roles.ts";
import { eventReadContracts, reads as registered } from "../../../packages/graph/src/reads/meetings.ts";
import { area, changeResolutions, eventResolutions, heldChangeResolutions, resolutions as allResolutions } from "./meetings.ts";

const reads = [...registered, ...eventReadContracts];
const resolutions = allResolutions.filter(proof => !changeResolutions.includes(proof));

function op(method: string, path: string, documentation: readonly string[] = [], version = "v1.0"): Source {
  return {
    kind: "operation", id: version + ":" + method + " " + path, version, topic: "Meetings", subgroup: "synthetic",
    method, path, operationId: "synthetic", documentation, grouped: [], selector: path.split("/")[1] ?? "",
    unusual: false, body: method !== "GET", parameters: [], scopes: [],
  };
}

function gap(method: string, path: string, documentation: string, version = "beta"): Source {
  return { kind: "documentation", id: version + ":" + documentation + "#" + method + " " + path, version,
    topic: "Meetings", subgroup: "synthetic", method, path, request: method + " " + path, documentation, scopes: [] };
}

function family(row: Source) {
  const found = classify(area, row);
  assert.ok(found, "unclassified " + row.id);
  return found;
}

test("scheduled meeting media, ad hoc call media and owners stay distinct", () => {
  const own = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/recordings", ["onlinemeeting-list-recordings"]));
  const other = family(op("GET", "/users/{user-id}/onlineMeetings/{onlineMeeting-id}/recordings", ["onlinemeeting-list-recordings"]));
  const call = family(op("GET", "/me/adhocCalls/{adhocCall-id}/recordings"));
  const transcript = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/transcripts", ["onlinemeeting-list-transcripts"]));
  assert.deepEqual([own.task, own.target, own.effect, own.status],
    ["list recordings", "signed-in user's online meeting recordings", "read", undefined]);
  assert.equal(other.target, "specified user's online meeting recordings");
  assert.deepEqual([call.target, call.status], ["signed-in user's ad hoc call recordings", "review"]);
  assert.equal(transcript.target, "signed-in user's online meeting transcripts");
  const content = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/recordings/{callRecording-id}/content", ["callrecording-get"]));
  assert.deepEqual([content.task, content.effect], ["download recording content", "read recorded content"]);
  assert.match(content.reason ?? "", /organizer-only/);
  const standalone = family(op("POST", "/me/onlineMeetings", ["application-post-onlinemeetings"]));
  assert.deepEqual([standalone.task, standalone.effect], ["create standalone online meeting", "create"]);
  assert.match(standalone.reason ?? "", /not on a calendar/);
  const byUrl = family(op("GET", "/me/onlineMeetings(joinWebUrl='{joinWebUrl}')", [], "beta"));
  assert.equal(byUrl.target, "signed-in user's online meetings by join URL");
});

test("notifications, membership and event lifecycle keep their own effects", () => {
  const sms = family(op("POST", "/me/onlineMeetings/{onlineMeeting-id}/sendVirtualAppointmentSms", ["virtualappointment-sendvirtualappointmentsms"]));
  assert.equal(sms.effect, "send SMS to attendees");
  const presenter = family(op("POST", "/solutions/virtualEvents/webinars/{virtualEventWebinar-id}/presenters", ["virtualevent-post-presenters"]));
  assert.deepEqual([presenter.task, presenter.effect], ["add presenter", "add presenter role"]);
  const register = family(op("POST", "/solutions/virtualEvents/townhalls/{virtualEventTownhall-id}/registrations", ["virtualeventwebinar-post-registrations"]));
  assert.deepEqual([register.target, register.effect], ["organization town hall registrations", "register participant"]);
  const cancel = family(op("POST", "/solutions/virtualEvents/webinars/{virtualEventWebinar-id}/registrations(email='{email}')/cancel"));
  assert.deepEqual([cancel.target, cancel.effect, cancel.status],
    ["organization webinar registrations by registrant email", "cancel registration", "review"]);
  const publish = family(gap("POST", "/solutions/virtualEvents/townhalls/{}/publish", "virtualeventtownhall-publish"));
  assert.deepEqual([publish.effect, publish.status], ["publish event to attendees", "review"]);
  assert.match(publish.reason ?? "", /no exact pinned OpenAPI operation/);
  const role = family(op("GET", "/solutions/virtualEvents/webinars/getByUserRole(role='{role}')", ["virtualeventwebinar-getbyuserrole"]));
  assert.equal(role.target, "organization webinars where the signed-in user holds a role");
});

test("application-only reads cite pinned evidence while undocumented writes stay in review", () => {
  const records = family(op("GET", "/communications/callRecords", ["callrecords-cloudcommunications-list-callrecords"]));
  assert.deepEqual([records.status, records.status === "excluded" && records.evidence],
    ["excluded", "callrecords-cloudcommunications-list-callrecords"]);
  assert.equal(family(op("POST", "/communications/callRecords")).status, "review");
  const bulk = family(op("GET", "/me/onlineMeetings/getAllRecordings(meetingOrganizerUserId='@meetingOrganizerUserId',startDateTime=@startDateTime,endDateTime=@endDateTime)"));
  assert.deepEqual([bulk.status, bulk.status === "excluded" && bulk.evidence],
    ["excluded", "https://learn.microsoft.com/en-us/graph/api/onlinemeeting-getallrecordings?view=graph-rest-1.0"]);
  assert.equal(family(op("GET", "/communications/onlineMeetings", ["onlinemeeting-get"])).status, "excluded");
  assert.equal(family(op("GET", "/me/onlineMeetings", ["onlinemeeting-get"])).status, undefined);
  const reactions = "/communications/onlineMeetingConversations/{id}/messages/{id}/reactions";
  const pages = ["engagementconversationdiscussionmessage-list-reactions"];
  assert.equal(family(op("GET", reactions, pages, "v1.0")).status, "excluded");
  assert.equal(family(op("GET", reactions, pages, "beta")).status, undefined);
  assert.equal(family(op("GET", "/solutions/virtualEvents/webinars", ["virtualeventsroot-list-webinars"])).status, "excluded");
  assert.equal(family(op("GET", "/me/virtualEvents/webinars", [], "beta")).status, "review");
});

test("unknown routes and other topics are not absorbed", () => {
  assert.equal(classify(area, op("GET", "/me/onlineMeetings/{onlineMeeting-id}/unknownThing")), undefined);
  assert.equal(classify(area, op("GET", "/me/messages")), undefined);
  assert.equal(classify(area, { ...op("GET", "/me/onlineMeetings"), topic: "Calendar" }), undefined);
  assert.throws(() => review(area, [op("GET", "/me/onlineMeetings", ["onlinemeeting-get"])]), /stale rules/);
});
// One synthetic source per wire operation. Both role rights share their lookup source, whose
// path keeps the documented {role} slot.
function synthetic() {
  return reads.flatMap(({ transport }) => {
    const role = eventRoleOps.get(transport.id);
    if (role?.role === "coOrganizer") return [];
    const path = role ? transport.path.replace(/\(role='\w+'\)$/, "(role='{role}')") : transport.path;
    return ["v1.0", "beta"].map(version => ({
      ...op("GET", path, [transport.documentation], version),
      id: version + ":" + transport.operationId, operationId: transport.operationId, scopes: [transport.scope],
    }));
  });
}
const covered = ["online-meetings", "meeting-attendance", "meeting-media", "virtual-event-role-lookup", "virtual-events",
  "virtual-event-sessions", "virtual-event-session-attendance", "virtual-event-presenters", "virtual-event-registration-settings"];

test("meeting and event resolutions select v1.0 reads, pair same-path beta alternates and keep role lookups closed", () => {
  const sources = synthetic();
  const pages = new Map(reads.flatMap(({ transport }) => ["v1.0", "beta"].map(version =>
    [version + ":api/" + transport.documentation + ".md", [transport.scope]] as const)));
  const scoped = { ...area, rules: area.rules.filter(rule => covered.includes(rule.id)) };
  const resolve = (proofs: readonly Resolution[]) =>
    resolveSources(families([scoped], sources), pages, trustedReads(reads), new Map([["Meetings", proofs]]));
  const pendingBeta = ["beta:me.ListOnlineMeetings", "beta:me.onlineMeetings.GetTranscriptsContent",
    "beta:solutions.virtualEvents.webinars.getByUserRole", "beta:solutions.virtualEvents.townhalls.getByUserRole"];
  const decisions = resolve(resolutions);
  assert.deepEqual(decisions.map(d => d.kind), sources.map(s => s.version === "v1.0" ? "selected"
    : pendingBeta.includes(s.id) ? "pending" : "alternate"));
  for (const kind of ["webinars", "townhalls"]) {
    const lookup = decisions.find(d => d.sourceId === "v1.0:solutions.virtualEvents." + kind + ".getByUserRole");
    assert.deepEqual([lookup?.transportId, lookup?.siblings], ["meetings." + kind + ".organizer", ["meetings." + kind + ".coOrganizer"]]);
  }
  assert.ok(resolutions.every(r => r.kind !== "excluded" && (r.target === "me" || r.target === "solutions")));
  assert.equal(resolve(resolutions.filter(r => r.kind !== "alternate")).filter(d => d.kind === "pending").length, sources.length / 2);
  const roleProof = resolutions.find(r => r.sourceId === "v1.0:solutions.virtualEvents.webinars.getByUserRole");
  assert.ok(roleProof && roleProof.kind === "selected" && roleProof.siblings?.[0]);
  const others = resolutions.filter(r => r !== roleProof);
  const [sibling] = roleProof.siblings;
  const { siblings: _, ...organizerOnly } = roleProof;
  const swapped: SiblingProof = { ...organizerOnly, kind: "selected" };
  assert.throws(() => resolve([...others, { ...sibling, siblings: [swapped] }]), /role pair/);
  assert.throws(() => resolve([...others, { ...roleProof, path: "/solutions/virtualEvents/webinars/getByUserRole(role='organizer')" }]),
    /source route/);
  assert.throws(() => resolve([...others, { ...roleProof, siblings: [] }]), /sibling|primary/);
  const literal = sources.map(s => s.id === roleProof.sourceId ? { ...s, path: "/solutions/virtualEvents/webinars/getByUserRole(role='organizer')" } : s);
  assert.throws(() => resolveSources(families([scoped], literal), pages, trustedReads(reads), new Map([["Meetings", resolutions]])),
    /role lookup route/);
});
test("organization-wide registration lists are application-only and documented roles and tenant controls are recorded", () => {
  const list = family(op("GET", "/solutions/virtualEvents/webinars/{virtualEventWebinar-id}/registrations", ["virtualeventregistration-list"]));
  assert.deepEqual([list.status, list.status === "excluded" && list.evidence], ["excluded", "virtualeventregistration-list"]);
  const cancel = family(gap("POST", "/solutions/virtualEvents/webinars/{}/cancel", "virtualeventwebinar-cancel", "v1.0"));
  assert.match(cancel.reason ?? "", /only the organizer can cancel/);
  const transcript = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}", ["calltranscript-get"]));
  assert.match(transcript.reason ?? "", /tenant administrator/);
});
test("retired meeting registration and virtual appointment resources are excluded with their own pages", () => {
  const registration = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/registration", ["meetingregistration-get"], "beta"));
  assert.deepEqual([registration.status, registration.status === "excluded" && registration.evidence], ["excluded", "meetingregistration-get"]);
  assert.match(registration.reason ?? "", /December 12, 2024/);
  const question = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/registration/customQuestions/$count", [], "beta"));
  assert.equal(question.status === "excluded" && question.evidence,
    "https://learn.microsoft.com/en-us/graph/api/meetingregistration-get?view=graph-rest-beta");
  const appointment = family(gap("GET", "/me/onlineMeetings/{}/virtualAppointment", "virtualappointment-get"));
  assert.deepEqual([appointment.status, appointment.status === "excluded" && appointment.evidence], ["excluded", "virtualappointment-get"]);
  const link = family(op("GET", "/me/onlineMeetings/{onlineMeeting-id}/getVirtualAppointmentJoinWebUrl()",
    ["virtualappointment-getvirtualappointmentjoinweburl"]));
  assert.equal(link.status, undefined);
  assert.equal(link.target, "signed-in user's virtual appointments");
});
test("webinar and town hall evidence covers exactly the separate event contracts", () => {
  assert.equal(registered.some(r => r.operation.topic === "meetings.events" || r.right.scopes.includes("VirtualEvent.Read")), false);
  const ids = eventResolutions.flatMap(r => r.kind === "selected"
    ? [r.transportId, ...(r.siblings ?? []).map(s => s.transportId)] : []);
  assert.deepEqual(ids.sort(), eventReadContracts.map(c => c.operation.op).sort());
  assert.ok(eventResolutions.every(proof => resolutions.includes(proof)));
  assert.equal(eventReadContracts.length, 22);
});
test("standalone meeting creation and organizer option changes resolve with exact effects and a bound preflight", () => {
  const sources = [...synthetic(),
    { ...op("POST", "/me/onlineMeetings", ["application-post-onlinemeetings"]), id: "v1.0:me.CreateOnlineMeetings",
      operationId: "me.CreateOnlineMeetings", scopes: ["OnlineMeetings.ReadWrite"] },
    { ...op("PATCH", "/me/onlineMeetings/{onlineMeeting-id}", ["onlinemeeting-update"]), id: "v1.0:me.UpdateOnlineMeetings",
      operationId: "me.UpdateOnlineMeetings", scopes: ["OnlineMeetings.ReadWrite"] }];
  const pages = new Map([...reads.flatMap(({ transport }) => ["v1.0", "beta"].map(version =>
    [version + ":api/" + transport.documentation + ".md", [transport.scope]] as const)),
  ["v1.0:api/application-post-onlinemeetings.md", ["OnlineMeetings.ReadWrite"]], ["v1.0:api/onlinemeeting-update.md", ["OnlineMeetings.ReadWrite"]]]);
  const scoped = { ...area, rules: area.rules.filter(rule => covered.includes(rule.id)) };
  const registry = trustedReads(reads);
  const transports = [...registry, ...trustedChanges(meetingChanges, registry)];
  const resolve = (proofs: readonly Resolution[]) =>
    resolveSources(families([scoped], sources), pages, transports, new Map([["Meetings", [...resolutions, ...proofs]]]));
  assert.deepEqual(allResolutions, [...resolutions, ...changeResolutions]);
  const decisions = resolve(changeResolutions);
  assert.deepEqual(decisions.filter(d => /^v1\.0:me\.(Get|Create|Update)OnlineMeetings$/.test(d.sourceId))
    .map(d => [d.sourceId, d.kind, d.transportId, d.preflights ?? []]), [
    ["v1.0:me.GetOnlineMeetings", "selected", "meetings.online.get", []],
    ["v1.0:me.CreateOnlineMeetings", "selected", "meetings.online.create", []],
    ["v1.0:me.UpdateOnlineMeetings", "selected", "meetings.online.options", ["v1.0:me.GetOnlineMeetings"]],
  ]);
  const [created, changed] = changeResolutions;
  assert.ok(created && changed && created.kind === "selected" && changed.kind === "selected");
  assert.throws(() => resolve([{ ...created, familyEffect: "delete" }, changed]));
  assert.throws(() => resolve([created, { ...changed, preflights: [] }]), /preflight/);
  assert.throws(() => resolve([created]), /lacks primary proof/);
});
test("held create-or-reuse proof selects only the own createOrGet source with its exact effect", () => {
  const sources = [...synthetic(), { ...op("POST", "/me/onlineMeetings/createOrGet", ["onlinemeeting-createorget"]),
    id: "v1.0:me.onlineMeetings.createOrGet", operationId: "me.onlineMeetings.createOrGet", scopes: ["OnlineMeetings.ReadWrite"] }];
  const pages = new Map([...reads.flatMap(({ transport }) => ["v1.0", "beta"].map(version =>
    [version + ":api/" + transport.documentation + ".md", [transport.scope]] as const)),
  ["v1.0:api/onlinemeeting-createorget.md", ["OnlineMeetings.ReadWrite"]]]);
  const scoped = { ...area, rules: area.rules.filter(rule => [...covered, "create-or-get-meeting"].includes(rule.id)) };
  const registry = trustedReads(reads);
  const transports = [...registry, ...trustedChanges(heldChanges, registry)];
  const resolve = (proofs: readonly Resolution[]) =>
    resolveSources(families([scoped], sources), pages, transports, new Map([["Meetings", [...resolutions, ...proofs]]]));
  const decision = resolve(heldChangeResolutions).find(d => d.sourceId === "v1.0:me.onlineMeetings.createOrGet");
  assert.deepEqual([decision?.kind, decision?.transportId], ["selected", "meetings.online.createOrGet"]);
  const [proof] = heldChangeResolutions;
  assert.ok(proof && proof.kind === "selected");
  assert.throws(() => resolve([{ ...proof, familyEffect: "create" }]));
  assert.throws(() => resolve([]), /lacks primary proof/);
  assert.equal(allResolutions.some(r => r.kind !== "excluded" && r.transportId === "meetings.online.createOrGet"), false);
});
