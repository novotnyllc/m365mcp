import { defineRead, type ReadSpec } from "../contracts.ts";

// Own online meetings only (/me). A calendar event is never treated as an online meeting, and no
// file, drive or calendar route offers alternate access: every meeting ID comes from
// meetings.online.find (the numeric join meeting ID a person types to join), and every report,
// recording and transcript ID comes from a listing of that same meeting. Recording and transcript
// reads exclude standalone meetings created without a calendar event, as documented. Content
// streams, join links, passcodes, content URLs, email addresses and directory identifiers are
// never projected. Virtual appointment client details are not part of these reads.
const shared = { source: "Online meetings", revision: "2", target: "me", effect: "read", version: "v1.0", method: "GET" } as const;
const meetingRef = { kind: "meetings.online", from: ["meetings.online.find"] } as const;
const meeting = {
  args: { meetingId: "id" }, ids: { "onlineMeeting-id": "meetingId" }, consumes: { meetingId: meetingRef },
} as const;
function child(slot: string, arg: string, kind: string, from: string, example: string) {
  return {
    args: { meetingId: "id", [arg]: "id" }, ids: { "onlineMeeting-id": "meetingId", [slot]: arg },
    consumes: { meetingId: meetingRef, [arg]: { kind, from: [from], parents: ["meetingId"] } },
    example: { meetingId: "MEETING_ID", [arg]: example },
  } as const;
}
const report = child("meetingAttendanceReport-id", "reportId", "meetings.attendanceReport", "meetings.attendance.reports", "REPORT_ID");
const recording = child("callRecording-id", "recordingId", "meetings.recording", "meetings.recordings.list", "RECORDING_ID");
const transcript = child("callTranscript-id", "transcriptId", "meetings.transcript", "meetings.transcripts.list", "TRANSCRIPT_ID");
const time = { nullable: "string" } as const;
const artifact = { id: "id", createdDateTime: time, endDateTime: time } as const;
const reportFields = { id: "id", meetingStartDateTime: time, meetingEndDateTime: time, totalParticipantCount: { nullable: "number" } } as const;
const meetingFields = { id: "id", subject: time, startDateTime: time, endDateTime: time, allowedPresenters: time,
  allowRecording: { nullable: "boolean" }, allowTranscription: { nullable: "boolean" }, recordAutomatically: { nullable: "boolean" } } as const;
const transcriptGate = " A tenant administrator can turn off transcript access.";
const scheduled = " Works only for meetings scheduled from a calendar event that haven't expired.";

const specs: readonly ReadSpec[] = [
  {
    ...shared, op: "meetings.online.find", topic: "meetings.online",
    label: { en: "Find meeting by join ID", es: "Buscar reunión por ID de unión", ja: "会議 ID で会議を検索" },
    description: "Find an online meeting you organize or were invited to by its numeric join meeting ID. Some older scheduled meetings have no join meeting ID. The passcode is never returned.",
    terms: "meeting ID reunión 会議 ID join", example: { joinMeetingId: "JOIN_MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings", operationId: "me.ListOnlineMeetings", documentation: "onlinemeeting-get", paging: "page",
    skipSelect: true, skipTop: true, args: { joinMeetingId: "id" },
    filter: { field: "joinMeetingIdSettings/joinMeetingId", op: "eq", arg: "joinMeetingId" },
    fields: { ...meetingFields, joinMeetingIdSettings: { joinMeetingId: "id" } }, produces: { field: "id", kind: "meetings.online" },
  },
  {
    ...shared, ...meeting, op: "meetings.online.get", topic: "meetings.online",
    label: { en: "Get online meeting", es: "Ver reunión en línea", ja: "オンライン会議を表示" },
    description: "Get schedule and recording settings for an online meeting you organize or were invited to.",
    terms: "meeting reunión 会議 online", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings/{onlineMeeting-id}", operationId: "me.GetOnlineMeetings", documentation: "onlinemeeting-get",
    paging: "single", fields: meetingFields,
  },
  {
    ...shared, ...meeting, op: "meetings.attendance.reports", topic: "meetings.attendance",
    label: { en: "List attendance reports", es: "Ver informes de asistencia", ja: "出席レポートを表示" },
    description: "List attendance report summaries for one of your online meetings. Microsoft returns at most the 50 most recent reports.",
    terms: "attendance asistencia 出席 report", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports", operationId: "me.onlineMeetings.ListAttendanceReports",
    documentation: "meetingattendancereport-list", paging: "page", fields: reportFields,
    produces: { field: "id", kind: "meetings.attendanceReport" },
  },
  {
    ...shared, ...report, op: "meetings.attendance.report", topic: "meetings.attendance",
    label: { en: "Get attendance report", es: "Ver informe de asistencia", ja: "出席レポートの詳細" },
    description: "Get one attendance report summary for one of your online meetings. Channel meetings are not supported.",
    terms: "attendance asistencia 出席 report", scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}",
    operationId: "me.onlineMeetings.GetAttendanceReports", documentation: "meetingattendancereport-get", paging: "single",
    fields: reportFields,
  },
  {
    ...shared, ...report, op: "meetings.attendance.records", topic: "meetings.attendance",
    label: { en: "List attendance records", es: "Ver registros de asistencia", ja: "出席記録を表示" },
    description: "List who attended one meeting session, with display name, meeting role, join and leave times and total time.",
    terms: "attendees asistentes 出席者 attendance", scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}/attendanceRecords",
    operationId: "me.onlineMeetings.attendanceReports.ListAttendanceRecords", documentation: "attendancerecord-list", paging: "page",
    fields: { id: "id", role: time, totalAttendanceInSeconds: { nullable: "number" },
      identity: { nullable: { displayName: time } },
      attendanceIntervals: [{ joinDateTime: time, leaveDateTime: time, durationInSeconds: { nullable: "number" } }] },
  },
  {
    ...shared, ...meeting, op: "meetings.recordings.list", topic: "meetings.recordings",
    label: { en: "List meeting recordings", es: "Ver grabaciones de reunión", ja: "会議の録画を表示" },
    description: "List recording times for one of your online meetings. Recording content is not included." + scheduled,
    terms: "recording grabación 録画", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingRecording.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/recordings", operationId: "me.onlineMeetings.ListRecordings",
    documentation: "onlinemeeting-list-recordings", paging: "page", fields: artifact, produces: { field: "id", kind: "meetings.recording" },
  },
  {
    ...shared, ...recording, op: "meetings.recordings.get", topic: "meetings.recordings",
    label: { en: "Get meeting recording", es: "Ver grabación de reunión", ja: "会議の録画の詳細" },
    description: "Get the times of one recording from one of your online meetings. Recording content is not included." + scheduled,
    terms: "recording grabación 録画", scope: "OnlineMeetingRecording.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/recordings/{callRecording-id}",
    operationId: "me.onlineMeetings.GetRecordings", documentation: "callrecording-get", paging: "single", fields: artifact,
  },
  {
    ...shared, ...meeting, op: "meetings.transcripts.list", topic: "meetings.transcripts",
    label: { en: "List meeting transcripts", es: "Ver transcripciones de reunión", ja: "会議の文字起こしを表示" },
    description: "List transcript times for one of your online meetings. Transcript text is not included." + scheduled + transcriptGate,
    terms: "transcript transcripción 文字起こし", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts", operationId: "me.onlineMeetings.ListTranscripts",
    documentation: "onlinemeeting-list-transcripts", paging: "page", fields: artifact, produces: { field: "id", kind: "meetings.transcript" },
  },
  {
    ...shared, ...transcript, op: "meetings.transcripts.get", topic: "meetings.transcripts",
    label: { en: "Get meeting transcript", es: "Ver transcripción de reunión", ja: "会議の文字起こしの詳細" },
    description: "Get the times of one transcript from one of your online meetings. Transcript text is not included." + scheduled + transcriptGate,
    terms: "transcript transcripción 文字起こし", scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}",
    operationId: "me.onlineMeetings.GetTranscripts", documentation: "calltranscript-get", paging: "single", fields: artifact,
  },
  {
    ...shared, ...transcript, op: "meetings.transcripts.content", topic: "meetings.transcripts",
    label: { en: "Read meeting transcript text", es: "Leer el texto de la transcripción", ja: "会議の文字起こしテキストを読む" },
    description: "Read the text of one transcript, with speaker names, from an online meeting you organized or were invited to on the calendar." +
      " The text is limited in size. Not available if a tenant administrator turned off transcript access or speaker attribution." + scheduled,
    terms: "transcript text speakers texto oradores 文字起こし 発言者", scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}/content",
    operationId: "me.onlineMeetings.GetTranscriptsContent", documentation: "calltranscript-get", paging: "single",
    binary: "transcript", fields: { text: "string" },
  },
];

export const reads = specs.map(spec => defineRead(spec));
