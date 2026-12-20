import { defineRead, type ReadSpec } from "../contracts.ts";

// Own online meetings only (/me). A calendar event is never treated as an online meeting: these
// reads start from an online meeting ID or the numeric join meeting ID a person types to join.
// Recording and transcript reads exclude standalone meetings created without a calendar event,
// as documented. Content streams, join links, passcodes, content URLs, email addresses and
// directory identifiers are never projected.
const shared = { source: "Online meetings", revision: "1", target: "me", effect: "read", version: "v1.0", method: "GET" } as const;
const meeting = { args: { meetingId: "id" }, ids: { "onlineMeeting-id": "meetingId" } } as const;
const report = {
  args: { meetingId: "id", reportId: "id" },
  ids: { "onlineMeeting-id": "meetingId", "meetingAttendanceReport-id": "reportId" },
} as const;
const time = { nullable: "string" } as const;
const artifact = { id: "id", createdDateTime: time, endDateTime: time } as const;
const reportFields = { id: "id", meetingStartDateTime: time, meetingEndDateTime: time, totalParticipantCount: { nullable: "number" } } as const;
const meetingFields = { id: "id", subject: time, startDateTime: time, endDateTime: time, allowedPresenters: time,
  allowRecording: { nullable: "boolean" }, allowTranscription: { nullable: "boolean" }, recordAutomatically: { nullable: "boolean" } } as const;

const specs = [
  {
    ...shared, ...meeting, op: "meetings.online.get", topic: "meetings.online",
    label: { en: "Get online meeting", es: "Ver reunión en línea", ja: "オンライン会議を表示" },
    description: "Get schedule and recording settings for an online meeting you organize or were invited to, by meeting ID.",
    terms: "meeting reunión 会議 online", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings/{onlineMeeting-id}", operationId: "me.GetOnlineMeetings", documentation: "onlinemeeting-get",
    paging: "single", fields: meetingFields,
  },
  {
    ...shared, op: "meetings.online.find", topic: "meetings.online",
    label: { en: "Find meeting by join ID", es: "Buscar reunión por ID de unión", ja: "会議 ID で会議を検索" },
    description: "Find an online meeting you organize or were invited to by its numeric join meeting ID. Some older scheduled meetings have no join meeting ID. The passcode is never returned.",
    terms: "meeting ID reunión 会議 ID join", example: { joinMeetingId: "JOIN_MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings", operationId: "me.ListOnlineMeetings", documentation: "onlinemeeting-get", paging: "page",
    skipSelect: true, skipTop: true, args: { joinMeetingId: "id" },
    filter: { field: "joinMeetingIdSettings/joinMeetingId", op: "eq", arg: "joinMeetingId" },
    fields: { ...meetingFields, joinMeetingIdSettings: { joinMeetingId: "id" } },
  },
  {
    ...shared, ...meeting, op: "meetings.attendance.reports", topic: "meetings.attendance",
    label: { en: "List attendance reports", es: "Ver informes de asistencia", ja: "出席レポートを表示" },
    description: "List attendance report summaries for one of your online meetings. Microsoft returns at most the 50 most recent reports.",
    terms: "attendance asistencia 出席 report", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports", operationId: "me.onlineMeetings.ListAttendanceReports",
    documentation: "meetingattendancereport-list", paging: "page", fields: reportFields,
  },
  {
    ...shared, ...report, op: "meetings.attendance.report", topic: "meetings.attendance",
    label: { en: "Get attendance report", es: "Ver informe de asistencia", ja: "出席レポートの詳細" },
    description: "Get one attendance report summary for one of your online meetings. Channel meetings are not supported.",
    terms: "attendance asistencia 出席 report", example: { meetingId: "MEETING_ID", reportId: "REPORT_ID" },
    scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}",
    operationId: "me.onlineMeetings.GetAttendanceReports", documentation: "meetingattendancereport-get", paging: "single",
    fields: reportFields,
  },
  {
    ...shared, ...report, op: "meetings.attendance.records", topic: "meetings.attendance",
    label: { en: "List attendance records", es: "Ver registros de asistencia", ja: "出席記録を表示" },
    description: "List who attended one meeting session, with display name, meeting role, join and leave times and total time.",
    terms: "attendees asistentes 出席者 attendance", example: { meetingId: "MEETING_ID", reportId: "REPORT_ID" },
    scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}/attendanceRecords",
    operationId: "me.onlineMeetings.attendanceReports.ListAttendanceRecords", documentation: "attendancerecord-list", paging: "page",
    fields: { id: "id", role: time, totalAttendanceInSeconds: { nullable: "number" },
      identity: { nullable: { displayName: time } },
      attendanceIntervals: [{ joinDateTime: time, leaveDateTime: time, durationInSeconds: { nullable: "number" } }] },
  },
  {
    ...shared, ...meeting, op: "meetings.recordings.list", topic: "meetings.recordings",
    label: { en: "List meeting recordings", es: "Ver grabaciones de reunión", ja: "会議の録画を表示" },
    description: "List recording times for one of your scheduled online meetings. Recording content is not included.",
    terms: "recording grabación 録画", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingRecording.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/recordings", operationId: "me.onlineMeetings.ListRecordings",
    documentation: "onlinemeeting-list-recordings", paging: "page", fields: artifact,
  },
  {
    ...shared, op: "meetings.recordings.get", topic: "meetings.recordings",
    args: { meetingId: "id", recordingId: "id" }, ids: { "onlineMeeting-id": "meetingId", "callRecording-id": "recordingId" },
    label: { en: "Get meeting recording", es: "Ver grabación de reunión", ja: "会議の録画の詳細" },
    description: "Get the times of one recording from one of your scheduled online meetings. Recording content is not included.",
    terms: "recording grabación 録画", example: { meetingId: "MEETING_ID", recordingId: "RECORDING_ID" },
    scope: "OnlineMeetingRecording.Read.All", path: "/me/onlineMeetings/{onlineMeeting-id}/recordings/{callRecording-id}",
    operationId: "me.onlineMeetings.GetRecordings", documentation: "callrecording-get", paging: "single", fields: artifact,
  },
  {
    ...shared, ...meeting, op: "meetings.transcripts.list", topic: "meetings.transcripts",
    label: { en: "List meeting transcripts", es: "Ver transcripciones de reunión", ja: "会議の文字起こしを表示" },
    description: "List transcript times for one of your scheduled online meetings. Transcript text is not included. A tenant administrator can turn off transcript access.",
    terms: "transcript transcripción 文字起こし", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts", operationId: "me.onlineMeetings.ListTranscripts",
    documentation: "onlinemeeting-list-transcripts", paging: "page", fields: artifact,
  },
  {
    ...shared, op: "meetings.transcripts.get", topic: "meetings.transcripts",
    args: { meetingId: "id", transcriptId: "id" }, ids: { "onlineMeeting-id": "meetingId", "callTranscript-id": "transcriptId" },
    label: { en: "Get meeting transcript", es: "Ver transcripción de reunión", ja: "会議の文字起こしの詳細" },
    description: "Get the times of one transcript from one of your scheduled online meetings. Transcript text is not included. A tenant administrator can turn off transcript access.",
    terms: "transcript transcripción 文字起こし", example: { meetingId: "MEETING_ID", transcriptId: "TRANSCRIPT_ID" },
    scope: "OnlineMeetingTranscript.Read.All", path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}",
    operationId: "me.onlineMeetings.GetTranscripts", documentation: "calltranscript-get", paging: "single", fields: artifact,
  },
] as const satisfies readonly ReadSpec[];

export const reads = specs.map(spec => defineRead(spec));
