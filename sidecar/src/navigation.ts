import type { Operation } from "./catalog.ts";

// Browse labels and hints never participate in grant selection.
export const families = [
  ["mail", "Outlook mail", ["mail", "shared-mail", "settings", "send"]],
  ["calendar", "Calendars and rooms", ["calendars", "shared-calendars", "rooms"]],
  ["meetings", "Online meetings", ["meetings", "attendance", "recordings", "transcripts"]],
  ["teams", "Teams and chat", ["teams", "channels", "chats", "presence", "apps"]],
  ["files", "Files and Excel", ["files", "sharing", "excel"]],
  ["sites", "Sites, lists and notes", ["sites", "lists", "notes", "site-notes"]],
  ["tasks", "To Do and Planner", ["tasks", "planner"]],
  ["people", "People and groups", ["profile", "directory", "contacts", "groups", "group-members"]],
  ["subscriptions", "Subscription metadata", ["advanced"]],
] as const;

const hints: Record<string, string> = {
  "list-mail-messages": "All folders. Filter isRead locally for unread mail.",
  "list-mail-folder-messages": "One folder. Use inbox for Inbox and filter isRead locally.",
  "get-calendar-view": "Default calendar occurrences. Convert both day boundaries to UTC.",
  "get-online-meeting": "Requires an online meeting ID, distinct from a calendar event ID.",
  "list-joined-teams": "Teams where you are a direct member.",
  "list-team-channels": "Channels within one team. Keep both team and channel IDs.",
  "list-channel-messages": "Root posts only, up to 50 per page.",
  "list-channel-message-replies": "Replies to one root post, using the same team and channel.",
  "list-chat-messages": "Messages within one chat, up to 50 per page.",
  "list-excel-worksheets": "Worksheets in one workbook. Preserve the exact sheet ID, including braces.",
  "get-excel-range": "Values in an A1-style cell range within one worksheet.",
  "get-sharepoint-site-by-path": "Use the SharePoint hostname for siteId and a sites/ or teams/ path.",
  "get-channel-files-folder": "Channel folder ID and parentReference.driveId. File access may vary.",
  "list-folder-files": "Child files and folders. Keep the drive ID and use the child ID for a workbook.",
  "list-todo-task-lists": "Start here for To Do. Read each list separately.",
  "list-todo-tasks": "One To Do list, including status and dueDateTime.",
  "list-planner-tasks": "My Planner assignments, including dueDateTime.",
  "list-plan-tasks": "One plan, including tasks assigned to others.",
  "send-mail": "Send plain text immediately to one recipient. Acceptance does not guarantee delivery.",
  "create-calendar": "Create an empty personal calendar.",
  "create-todo-task-list": "Create an empty To Do list.",
};
export function outcome(rule: Operation) {
  if (["notes", "site-notes", "recordings", "transcripts", "advanced"].includes(rule.area))
    return rule.operation.replaceAll("-", " ") + " (metadata only)";
  return hints[rule.operation] ?? rule.operation.replaceAll("-", " ");
}

const aliases = new Map([
  ["email", "mail"], ["emails", "mail"], ["outlook", "mail"], ["onedrive", "drive"],
  ["document", "file"], ["files", "file"], ["teams", "team"], ["meetings", "meeting"],
  ["appointment", "meeting"], ["appointments", "meeting"], ["messages", "message"],
]);
const intent: Record<string, string> = {
  "get-calendar-view": "calendar upcoming meeting tomorrow today schedule",
  "list-mail-messages": "unread mail mailbox",
  "list-mail-folder-messages": "unread inbox mail",
  "list-excel-worksheets": "worksheet workbook spreadsheet",
  "list-todo-task-lists": "todo task lists",
  "list-todo-tasks": "todo tasks due",
  "list-planner-tasks": "planner tasks due",
  "get-channel-files-folder": "team channel file folder",
  "list-joined-teams": "teams",
  "list-chats": "chat",
  "send-mail": "send mail message",
};
export function rank(visible: Operation[], query?: string) {
  const terms = query?.toLowerCase().replace(/\bto[ -]do\b/g, "todo").replace(/[?.!]+$/, "")
    .split(/[\s-]+/).filter((t) => !/^(a|the|in|on|what's|is|my|show|me|please|an|to|for)$/.test(t))
    .map((term) => aliases.get(term) ?? term);
  function score(rule: Operation) {
    const name = rule.operation;
    if (!terms) return rule.required?.length === 0 ? 1 : 0;
    if (!terms.length) return -1;
    if (name === query) return 1000;
    if (rule.effect === "read" && (terms.includes("create") || terms.includes("send"))) return -1;
    if (rule.effect !== "read") {
      if (name === "create-todo-task-list")
        return /^create (?:a )?(?:new )?(?:to[ -]?do )?(?:task )?list[.!?]?$/i.test(query ?? "") ? 1 : -1;
      if (name === "create-calendar" && terms.includes("meeting")) return -1;
      if (!terms.includes(name.split("-")[0]!)) return -1;
    }
    const cues = intent[name] ?? "";
    const words = [name, rule.area, cues, rule.description].join(" ").toLowerCase();
    if (!terms.every((t) => words.includes(t))) return -1;
    return terms.filter((t) => cues.includes(t)).length * 2 + terms.filter((t) => name.includes(t)).length
      + Number(!!rule.projection);
  }
  return visible.map((rule) => ({ rule, score: score(rule) })).filter(({ score }) => score >= 0)
    .sort((a, b) => b.score - a.score ||
      Number(a.rule.effect !== "read") - Number(b.rule.effect !== "read") ||
      a.rule.operation.localeCompare(b.rule.operation))
    .map(({ rule }) => rule);
}

// Map a typed argument to its producer. Keep the parent IDs used for the source call.
const sources: Record<string, string> = {
  userId: "list-users", groupId: "list-groups", messageId: "list-mail-messages",
  mailFolderId: "list-mail-folders", eventId: "get-calendar-view", calendarId: "list-calendars",
  chatId: "list-chats", chatMessageId: "list-chat-messages", teamId: "list-joined-teams",
  channelId: "list-team-channels", driveId: "list-drives", driveItemId: "list-folder-files",
  workbookWorksheetId: "list-excel-worksheets", workbookTableId: "list-excel-tables",
  todoTaskListId: "list-todo-task-lists", todoTaskId: "list-todo-tasks",
  plannerTaskId: "list-planner-tasks", plannerPlanId: "list-group-planner-plans",
  plannerBucketId: "list-plan-buckets", contactId: "list-outlook-contacts",
  contactFolderId: "list-contact-folders", roomId: "list-room-list-rooms",
  callRecordingId: "list-meeting-recordings", callTranscriptId: "list-meeting-transcripts",
  meetingAttendanceReportId: "list-meeting-attendance-reports", siteId: "search-sharepoint-sites",
  baseItemId: "list-sharepoint-site-items", baseSitePageId: "list-sharepoint-site-pages",
  listId: "list-sharepoint-site-lists", listItemId: "list-sharepoint-site-list-items",
  listItemVersionId: "list-sharepoint-site-list-item-versions", columnDefinitionId: "list-sharepoint-list-columns",
  notebookId: "list-onenote-notebooks", onenoteSectionId: "list-all-onenote-sections",
  sectionGroupId: "list-sharepoint-site-onenote-notebook-section-groups",
  subscriptionId: "list-subscriptions", sensitivityLabelId: "list-sensitivity-labels",
};
export function relationships(rule: Operation, tools: readonly string[]) {
  const { operation, area } = rule;
  const inputs = [];
  for (const argument of rule.required ?? []) {
    if (!argument.endsWith("Id")) continue;
    let source = sources[argument];
    if (operation === "get-sharepoint-site-by-path") source = undefined;
    if (argument === "driveId" && rule.required?.includes("siteId")) source = "list-sharepoint-site-drives";
    if (argument === "eventId" && rule.required?.includes("calendarId")) source = "list-specific-calendar-events";
    if (argument === "calendarId" && area === "shared-calendars") source = "list-shared-calendars";
    if (argument === "messageId" && area === "shared-mail") source = "list-shared-mailbox-messages";
    if (argument === "mailFolderId" && area === "shared-mail") source = "list-shared-mailbox-folders";
    if (argument === "chatMessageId" && area === "channels") source = "list-channel-messages";
    if (argument === "notebookId" && area === "site-notes") source = "list-sharepoint-site-onenote-notebooks";
    if (argument === "onenoteSectionId" && area === "site-notes") source = "list-sharepoint-site-onenote-notebook-sections";
    if (argument === "driveItemId" && operation === "list-folder-files") source = "get-drive-root-item";
    if (source && tools.includes(source))
      inputs.push({ argument, operation: source, field: source === "get-drive-root-item" ? "id" : "value[].id" });
    else inputs.push({ argument, source: "supply directly" });
  }
  if (operation === "list-folder-files" && tools.includes("get-channel-files-folder")) {
    inputs.push({ argument: "driveId", operation: "get-channel-files-folder", field: "parentReference.driveId" },
      { argument: "driveItemId", operation: "get-channel-files-folder", field: "id" });
  }
  return inputs;
}
