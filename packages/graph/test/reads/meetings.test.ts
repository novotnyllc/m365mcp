import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { reads } from "../../src/reads/meetings.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const meetingId = "MSo1N2Y5ZGFjYy03MWJm_A==";
const otherMeeting = "MSoOtherMeeting";
const reportId = "c9b6db1c-d5eb-427d-a5c0-20088d9b22d7";
const recordingId = "VjIjIzFkYzE3_MA==";
const transcriptId = "MSMjMCMjZDAw";
const base = "/me/onlineMeetings/" + encodeURIComponent(meetingId);
const time = "2026-01-01T10:00:00Z";
const meeting = { id: meetingId, subject: "Plan", startDateTime: time, endDateTime: time, allowedPresenters: "organizer",
  allowRecording: true, allowTranscription: null, recordAutomatically: false };
const leaks = { joinWebUrl: "https://teams.example/join", chatInfo: { threadId: "19:x" }, participants: { organizer: { upn: "a@b" } },
  audioConferencing: { tollNumber: "+1" }, recordingContentUrl: "https://graph.example/c", transcriptContentUrl: "https://graph.example/t",
  content: "WEBVTT", meetingOrganizer: { user: { id: "u" } }, emailAddress: "pat@example.test", "@odata.etag": "W/1" };
const artifact = (id: string) => ({ id, createdDateTime: time, endDateTime: null });
const report = { id: reportId, meetingStartDateTime: time, meetingEndDateTime: time, totalParticipantCount: 3 };
const ref = /^ref_[A-Za-z0-9_-]+\.[A-Za-z0-9_-]{22}$/;
// Exact keys and values injected into provider responses. Opaque references are random, so
// substring checks would reject legitimate output; only exact keys and values count as leaks.
const injected = { ...leaks, passcode: "secret", isPasscodeRequired: true, tenantId: "t", "@odata.type": "#x", id: "hidden" };
function leaves(value: unknown, keys: Set<string>, values: Set<unknown>) {
  if (Array.isArray(value)) for (const item of value) leaves(item, keys, values);
  else if (value && typeof value === "object") {
    for (const [key, item] of Object.entries(value)) {
      keys.add(key);
      leaves(item, keys, values);
    }
  } else if (typeof value === "string") values.add(value);
}
const forbiddenKeys = new Set<string>();
const forbiddenValues = new Set<unknown>(["dir"]);
leaves(injected, forbiddenKeys, forbiddenValues);
forbiddenKeys.delete("id");
function leaked(page: unknown) {
  const keys = new Set<string>();
  const values = new Set<unknown>();
  leaves(page, keys, values);
  return [...[...keys].filter(key => forbiddenKeys.has(key) || key.startsWith("@")).map(key => "key " + key),
    ...[...values].filter(value => forbiddenValues.has(value)).map(value => "value " + String(value))];
}

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) { const key = String(records.size + 1).padStart(30, "a"); records.set(key, data); return key; },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "test", generation: 1, revision: 1,
    rev: "current", policyVersion: "v1", rights: reads.map(r => r.right), recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let response: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return response instanceof Response ? response : Response.json(response);
  });
  async function request(op: string, args: object, path: string, query: Record<string, string>, result: unknown) {
    response = result;
    const before = calls.length;
    const page = await reader.read(grant, op, args);
    assert.equal(calls.length, before + 1, op);
    const url = new URL(calls[before]?.url ?? "");
    assert.equal(calls[before]?.method, "GET");
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0" + path, op);
    assert.deepEqual(Object.fromEntries(url.searchParams), query, op);
    assert.deepEqual(leaked(page), [], op);
    return page;
  }
  async function denied(op: string, args: object, code = "invalid_arguments", allowed = grant) {
    const before = calls.length;
    await assert.rejects(reader.read(allowed, op, args), { code });
    assert.equal(calls.length, before, op);
  }
  async function wrong(op: string, args: object, result: unknown) {
    response = result;
    const before = calls.length;
    await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    assert.equal(calls.length, before + 1, op);
  }
  async function media(op: string, args: object, result: Response) {
    response = result;
    const before = calls.length;
    try {
      return await reader.read(grant, op, args);
    } finally {
      assert.equal(calls.length, before + 1, op);
    }
  }
  return { grant, request, denied, wrong, media, calls };
}

function only(page: { items: Record<string, unknown>[] }, field = "id") {
  const value = page.items[0]?.[field];
  assert.equal(page.items.length, 1);
  assert.match(String(value), ref);
  return String(value);
}

// Single reads return the item ID as a reference too, never the raw Graph ID.
function same(page: { items: Record<string, unknown>[] }, expected: Record<string, unknown>) {
  only(page);
  assert.deepEqual({ ...page.items[0], id: expected.id }, expected);
}

test("meeting reads chain from a join meeting ID through protected meeting and artifact references", async t => {
  const { request } = fixture(t);
  const found = await request("meetings.online.find", { joinMeetingId: "1234567890" }, "/me/onlineMeetings",
    { $filter: "joinMeetingIdSettings/joinMeetingId eq '1234567890'" },
    { value: [{ ...meeting, ...leaks, joinMeetingIdSettings: { joinMeetingId: "1234567890", passcode: "secret", isPasscodeRequired: true } }] });
  const meetingRef = only(found);
  assert.deepEqual(found.items[0], { ...meeting, id: meetingRef, joinMeetingIdSettings: { joinMeetingId: "1234567890" } });
  const select = "id,subject,startDateTime,endDateTime,allowedPresenters,allowRecording,allowTranscription,recordAutomatically";
  same(await request("meetings.online.get", { meetingId: meetingRef }, base, { $select: select }, { ...meeting, ...leaks }), meeting);
  const reportSelect = "id,meetingStartDateTime,meetingEndDateTime,totalParticipantCount";
  const reports = await request("meetings.attendance.reports", { meetingId: meetingRef }, base + "/attendanceReports",
    { $select: reportSelect, $top: "5" }, { value: [{ ...report, ...leaks }] });
  const reportRef = only(reports);
  const both = { meetingId: meetingRef, reportId: reportRef };
  same(await request("meetings.attendance.report", both, base + "/attendanceReports/" + reportId,
    { $select: reportSelect }, { ...report, ...leaks }), report);
  const record = { role: "Presenter", totalAttendanceInSeconds: 60, identity: { displayName: "Pat" },
    attendanceIntervals: [{ joinDateTime: time, leaveDateTime: time, durationInSeconds: 60 }] };
  assert.deepEqual((await request("meetings.attendance.records", both, base + "/attendanceReports/" + reportId + "/attendanceRecords",
    { $select: "role,totalAttendanceInSeconds,identity,attendanceIntervals", $top: "5" },
    { value: [{ ...record, ...leaks, id: "hidden", identity: { "@odata.type": "#x", id: "dir", tenantId: "t", displayName: "Pat" } }] })).items, [record]);
  for (const [kind, id, arg] of [["recordings", recordingId, "recordingId"], ["transcripts", transcriptId, "transcriptId"]] as const) {
    const listed = await request("meetings." + kind + ".list", { meetingId: meetingRef }, base + "/" + kind,
      { $select: "id,createdDateTime,endDateTime", $top: "5" }, { value: [{ ...artifact(id), ...leaks }] });
    const itemRef = only(listed);
    same(await request("meetings." + kind + ".get", { meetingId: meetingRef, [arg]: itemRef },
      base + "/" + kind + "/" + encodeURIComponent(id), { $select: "id,createdDateTime,endDateTime" }, { ...artifact(id), ...leaks }),
    artifact(id));
  }
});

test("raw IDs, wrong reference kinds, other meetings and missing rights are refused before a request", async t => {
  const { request, denied, wrong, grant } = fixture(t);
  const findMeeting = async (id: string) => only(await request("meetings.online.find", { joinMeetingId: "1" }, "/me/onlineMeetings",
    { $filter: "joinMeetingIdSettings/joinMeetingId eq '1'" }, { value: [{ ...meeting, id, joinMeetingIdSettings: { joinMeetingId: "1" } }] }));
  const meetingRef = await findMeeting(meetingId);
  const otherRef = await findMeeting(otherMeeting);
  const reportRef = only(await request("meetings.attendance.reports", { meetingId: meetingRef }, base + "/attendanceReports",
    { $select: "id,meetingStartDateTime,meetingEndDateTime,totalParticipantCount", $top: "5" }, { value: [report] }));
  await denied("meetings.online.get", { meetingId });
  await denied("meetings.online.get", { meetingId: reportRef });
  await denied("meetings.attendance.report", { meetingId: otherRef, reportId: reportRef });
  await denied("meetings.attendance.report", { meetingId: meetingRef, reportId });
  await denied("meetings.recordings.get", { meetingId: meetingRef, recordingId: reportRef });
  await denied("meetings.online.find", { joinMeetingId: "https://teams.example/join" });
  await denied("meetings.online.find", { joinMeetingId: "1' or true" });
  await denied("meetings.online.find", { joinMeetingId: "1", limit: 2 });
  await denied("meetings.online.get", { meetingId: meetingRef, userId: "other" });
  await denied("meetings.transcripts.list", { meetingId: meetingRef }, "unavailable",
    { ...grant, rights: grant.rights.filter(r => r.id !== "meetings.transcripts.list") });
  await wrong("meetings.online.get", { meetingId: meetingRef }, { ...meeting, id: otherMeeting });
  await wrong("meetings.online.find", { joinMeetingId: "1" }, { value: [{ ...meeting, joinMeetingIdSettings: { joinMeetingId: "2" } }] });
});

test("each read is a separate authority with its own documented delegated scope and no file or calendar route", () => {
  assert.deepEqual(Object.fromEntries(reads.map(r => [r.operation.op, r.right.scopes])), {
    "meetings.online.find": ["OnlineMeetings.Read"],
    "meetings.online.get": ["OnlineMeetings.Read"],
    "meetings.attendance.reports": ["OnlineMeetingArtifact.Read.All"],
    "meetings.attendance.report": ["OnlineMeetingArtifact.Read.All"],
    "meetings.attendance.records": ["OnlineMeetingArtifact.Read.All"],
    "meetings.recordings.list": ["OnlineMeetingRecording.Read.All"],
    "meetings.recordings.get": ["OnlineMeetingRecording.Read.All"],
    "meetings.transcripts.list": ["OnlineMeetingTranscript.Read.All"],
    "meetings.transcripts.get": ["OnlineMeetingTranscript.Read.All"],
    "meetings.transcripts.content": ["OnlineMeetingTranscript.Read.All"],
  });
  for (const r of reads) {
    assert.equal(r.right.id, r.operation.op);
    assert.equal(r.transport.target, "me");
    assert.match(r.transport.path, /^\/me\/onlineMeetings(\/|$)/);
    assert.doesNotMatch(r.transport.path + r.transport.preconditions, /drive|calendar|events|users|recordings\/\{[^}]+\}\/content/i);
  }
  for (const op of ["meetings.recordings.list", "meetings.recordings.get", "meetings.transcripts.list", "meetings.transcripts.get",
    "meetings.transcripts.content"]) {
    assert.match(reads.find(r => r.operation.op === op)?.right.description ?? "", /scheduled from a calendar event/);
  }
  for (const op of ["meetings.transcripts.list", "meetings.transcripts.get", "meetings.transcripts.content"]) {
    assert.match(reads.find(r => r.operation.op === op)?.right.description ?? "", /tenant administrator/);
  }
});
test("transcript text needs a transcript reference from the same meeting and returns bounded VTT only", async t => {
  const { request, denied, media, calls } = fixture(t);
  const find = async (id: string) => only(await request("meetings.online.find", { joinMeetingId: "1" }, "/me/onlineMeetings",
    { $filter: "joinMeetingIdSettings/joinMeetingId eq '1'" }, { value: [{ ...meeting, id, joinMeetingIdSettings: { joinMeetingId: "1" } }] }));
  const meetingRef = await find(meetingId);
  const otherRef = await find(otherMeeting);
  const list = (ref: string, path: string, id: string) => request("meetings.transcripts.list", { meetingId: ref }, path + "/transcripts",
    { $select: "id,createdDateTime,endDateTime", $top: "5" }, { value: [artifact(id)] });
  const transcriptRef = only(await list(meetingRef, base, transcriptId));
  const recordingRef = only(await request("meetings.recordings.list", { meetingId: meetingRef }, base + "/recordings",
    { $select: "id,createdDateTime,endDateTime", $top: "5" }, { value: [artifact(recordingId)] }));
  const vtt = (body: string, type = "text/vtt") => new Response(body, { headers: { "Content-Type": type } });
  const text = "WEBVTT\n\n00:00:00.000 --> 00:00:01.000\n<v Pat>Hello";
  const args = { meetingId: meetingRef, transcriptId: transcriptRef };
  assert.deepEqual(await media("meetings.transcripts.content", args, vtt(text)), { items: [{ text }], complete: true });
  const call = calls.at(-1);
  assert.ok(call);
  assert.equal(call.url, "https://graph.microsoft.com/v1.0" + base + "/transcripts/" + transcriptId + "/content");
  assert.equal(call.headers.get("Accept"), "text/vtt");
  await assert.rejects(media("meetings.transcripts.content", args, vtt(text, "text/plain")), { code: "provider_error" });
  await assert.rejects(media("meetings.transcripts.content", args,
    Response.json({ error: { innerError: { code: "SpeakerAttributionNotAllowed" } } }, { status: 403 })), { code: "unavailable" });
  await assert.rejects(media("meetings.transcripts.content", args, vtt("WEBVTT\n\n" + "x".repeat(12_001))), { code: "too_large" });
  await denied("meetings.transcripts.content", { meetingId: meetingRef, transcriptId });
  await denied("meetings.transcripts.content", { meetingId: meetingRef, transcriptId: recordingRef });
  await denied("meetings.transcripts.content", { meetingId: otherRef, transcriptId: transcriptRef });
  await denied("meetings.transcripts.content", { meetingId: meetingRef, transcriptId: transcriptRef, format: "text" });
  assert.equal(reads.some(r => /recordings\/\{[^}]+\}\/content/.test(r.transport.path)), false);
});
test("leak checks match exact injected keys and values, not fragments of opaque references", () => {
  const marker = "ref_" + "a".repeat(30) + ".j4SSrS7upnMuUYJt8DMASw";
  assert.match(marker, ref);
  assert.deepEqual(leaked({ items: [{ id: marker, subject: "https in a subject", note: "secretly" }], complete: true }), []);
  assert.deepEqual(leaked({ items: [{ id: marker, participants: { organizer: { upn: "x" } } }] }),
    ["key participants", "key organizer", "key upn"]);
  assert.deepEqual(leaked({ items: [{ subject: "https://teams.example/join", meta: { "@odata.etag": "e" } }] }),
    ["key @odata.etag", "value https://teams.example/join"]);
  for (const key of ["joinWebUrl", "passcode", "isPasscodeRequired", "emailAddress", "tenantId", "recordingContentUrl",
    "transcriptContentUrl", "content", "meetingOrganizer", "tollNumber", "upn"]) assert.ok(forbiddenKeys.has(key), key);
  assert.equal(forbiddenKeys.has("id"), false);
});
