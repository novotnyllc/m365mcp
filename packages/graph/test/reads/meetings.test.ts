import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import type { ReadContract } from "../../src/contracts.ts";
import { reads } from "../../src/reads/meetings.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const meetingId = "MSo1N2Y5ZGFjYy03MWJm_A==";
const reportId = "c9b6db1c-d5eb-427d-a5c0-20088d9b22d7";
const byOp = new Map(reads.map(read => [read.operation.op, read]));

function read(op: string) {
  const found = byOp.get(op);
  assert.ok(found, op);
  return found;
}

function fixture(t: TestContext, contracts: readonly ReadContract[], respond: (request: Request) => Response) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = { exec(query: string, ...params: (string | number)[]) { return db.prepare(query).all(...params); } };
  let record: string | undefined;
  const store = { async get() { return record; }, async put(_: string, value: string) { record = value; return "cursor-value-for-tests"; } };
  const calls: Request[] = [];
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first", generation: 1, revision: 1,
    rev: "current", policyVersion: "v1", rights: contracts.map(contract => contract.right), recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => { calls.push(request); return respond(request); });
  return { reader: new MailReader(() => store, sql, reads), grant, calls };
}

const expected = [
  {
    op: "meetings.online.get", args: { meetingId }, path: "/me/onlineMeetings/" + encodeURIComponent(meetingId),
    select: "id,subject,startDateTime,endDateTime,allowedPresenters,allowRecording,allowTranscription,recordAutomatically",
    item: { id: meetingId, subject: "Plan", startDateTime: "2026-01-01T10:00:00Z", endDateTime: "2026-01-01T11:00:00Z",
      allowedPresenters: "organizer", allowRecording: true, allowTranscription: null, recordAutomatically: false },
    leak: { joinWebUrl: "https://teams.example/join", chatInfo: { threadId: "19:x" }, participants: { organizer: { upn: "a@b" } },
      joinMeetingIdSettings: { passcode: "secret" }, videoTeleconferenceId: "1" },
  },
  {
    op: "meetings.attendance.reports", args: { meetingId }, path: "/me/onlineMeetings/" + encodeURIComponent(meetingId) + "/attendanceReports",
    select: "id,meetingStartDateTime,meetingEndDateTime,totalParticipantCount", page: true,
    item: { id: reportId, meetingStartDateTime: "2026-01-01T10:00:00Z", meetingEndDateTime: "2026-01-01T11:00:00Z", totalParticipantCount: 3 },
    leak: { externalEventInformation: [{ applicationId: "x" }], attendanceRecords: [{ emailAddress: "a@b" }] },
  },
  {
    op: "meetings.attendance.report", args: { meetingId, reportId },
    path: "/me/onlineMeetings/" + encodeURIComponent(meetingId) + "/attendanceReports/" + reportId,
    select: "id,meetingStartDateTime,meetingEndDateTime,totalParticipantCount",
    item: { id: reportId, meetingStartDateTime: null, meetingEndDateTime: null, totalParticipantCount: null },
    leak: { attendanceRecords: [{ emailAddress: "a@b" }] },
  },
  {
    op: "meetings.attendance.records", args: { meetingId, reportId }, page: true,
    path: "/me/onlineMeetings/" + encodeURIComponent(meetingId) + "/attendanceReports/" + reportId + "/attendanceRecords",
    select: "id,role,totalAttendanceInSeconds,identity,attendanceIntervals",
    item: { id: "rec", role: "Presenter", totalAttendanceInSeconds: 60, identity: { displayName: "Pat" },
      attendanceIntervals: [{ joinDateTime: "2026-01-01T10:00:00Z", leaveDateTime: "2026-01-01T10:01:00Z", durationInSeconds: 60 }] },
    leak: { emailAddress: "pat@example.test", registrationId: "r", externalRegistrationInformation: { referrer: "x" },
      engagements: [{ kind: "x" }] },
    nested: { identity: { "@odata.type": "#microsoft.graph.communicationsUserIdentity", id: "directory-id", tenantId: "tenant" } },
  },
  {
    op: "meetings.recordings.list", args: { meetingId }, page: true,
    path: "/me/onlineMeetings/" + encodeURIComponent(meetingId) + "/recordings", select: "id,createdDateTime,endDateTime",
    item: { id: "rec", createdDateTime: "2026-01-01T10:00:00Z", endDateTime: "2026-01-01T11:00:00Z" },
    leak: { recordingContentUrl: "https://graph.example/content", content: "BYTES", meetingOrganizer: { user: { id: "u" } },
      callId: "c", contentCorrelationId: "k", meetingId },
  },
  {
    op: "meetings.transcripts.list", args: { meetingId }, page: true,
    path: "/me/onlineMeetings/" + encodeURIComponent(meetingId) + "/transcripts", select: "id,createdDateTime,endDateTime",
    item: { id: "tr", createdDateTime: "2026-01-01T10:00:00Z", endDateTime: null },
    leak: { transcriptContentUrl: "https://graph.example/content", content: "WEBVTT", metadataContent: "x",
      meetingOrganizer: { user: { id: "u" } }, callId: "c", meetingId },
  },
] as const;

test("each own-meeting read sends its documented v1.0 request and projects only reviewed fields", async t => {
  assert.deepEqual(reads.map(r => r.operation.op).sort(), expected.map(e => e.op).sort());
  for (const e of expected) {
    const contract = read(e.op);
    const raw = { ...e.item, ...e.leak, ...("nested" in e ? { identity: { ...e.item.identity, ...e.nested.identity } } : {}),
      "@odata.etag": "W/1" };
    const { reader, grant, calls } = fixture(t, [contract], () =>
      Response.json("page" in e ? { "@odata.context": "ctx", value: [raw] } : { "@odata.context": "ctx", ...raw }));
    const result = await reader.read(grant, e.op, e.args);
    assert.deepEqual(result, { items: [e.item], complete: true }, e.op);
    const call = calls.at(-1);
    assert.ok(call);
    const url = new URL(call.url);
    assert.equal(call.method, "GET");
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0" + e.path);
    assert.deepEqual(Object.fromEntries(url.searchParams), { $select: e.select, ...("page" in e ? { $top: "5" } : {}) });
    assert.equal(contract.transport.target, "me");
  }
});

test("each read is a separate authority with its own documented delegated scope", () => {
  const scopes = Object.fromEntries(reads.map(r => [r.operation.op, r.right.scopes]));
  assert.deepEqual(scopes, {
    "meetings.online.get": ["OnlineMeetings.Read"],
    "meetings.attendance.reports": ["OnlineMeetingArtifact.Read.All"],
    "meetings.attendance.report": ["OnlineMeetingArtifact.Read.All"],
    "meetings.attendance.records": ["OnlineMeetingArtifact.Read.All"],
    "meetings.recordings.list": ["OnlineMeetingRecording.Read.All"],
    "meetings.transcripts.list": ["OnlineMeetingTranscript.Read.All"],
  });
  for (const r of reads) {
    assert.equal(r.right.id, r.operation.op);
    assert.ok(r.transport.path.startsWith("/me/onlineMeetings/"));
    assert.equal(r.operation.args.additionalProperties, false);
  }
});

test("wrong rights, inputs or returned IDs are denied before or after one request", async t => {
  const recordings = read("meetings.recordings.list");
  const transcripts = read("meetings.transcripts.list");
  const { reader, grant, calls } = fixture(t, [transcripts], () => Response.json({ id: "other" }));
  await assert.rejects(reader.read(grant, recordings.operation.op, { meetingId }), { code: "unavailable" });
  for (const change of [{ meetingId: "a/b" }, { meetingId: "" }, { userId: "someone" }, { meetingId, joinWebUrl: "x" },
    { meetingId, $filter: "raw" }, { meetingId, limit: 11 }]) {
    await assert.rejects(reader.read(grant, transcripts.operation.op, change), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  const single = fixture(t, [read("meetings.online.get"), read("meetings.attendance.report")], () => Response.json({ id: "other" }));
  await assert.rejects(single.reader.read(single.grant, "meetings.online.get", { meetingId }), { code: "provider_error" });
  await assert.rejects(single.reader.read(single.grant, "meetings.attendance.report", { meetingId }), { code: "invalid_arguments" });
  await assert.rejects(single.reader.read(single.grant, "meetings.attendance.report", { meetingId, reportId }), { code: "provider_error" });
  assert.equal(single.calls.length, 2);
});
