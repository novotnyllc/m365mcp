import { GraphError } from "./transport.ts";

export const delegatedScopes: readonly string[] = Object.freeze([
  "User.Read", "Mail.Read", "Mail.ReadWrite", "Mail.Send",
  "Calendars.ReadBasic", "Calendars.Read.Shared", "Calendars.Read", "MailboxSettings.Read",
  "Place.Read.All", "Files.ReadWrite", "Files.Read", "ShortNotes.Read",
  "Mail.ReadBasic", "User.Read.All", "Mail.Read.Shared", "OnlineMeetings.Read",
  "OnlineMeetingArtifact.Read.All", "OnlineMeetingRecording.Read.All", "OnlineMeetingTranscript.Read.All", "Notes.Read",
  "Notes.Read.All", "User.ReadBasic.All", "Contacts.Read", "People.Read",
  "Sites.Read.All", "TermStore.Read.All", "Tasks.Read", "Team.ReadBasic.All",
  "Presence.Read", "TeamMember.Read.All", "Channel.ReadBasic.All", "ChannelMember.Read.All",
  "Chat.ReadBasic", "Chat.Read", "ChannelMessage.Read.All", "Presence.Read.All",
  "TeamsTab.Read.All", "VirtualEvent.Read", "ProfilePhoto.Read.All", "Contacts.Read.Shared",
  "GroupMember.Read.All", "Group-Conversation.Read.All", "TeamworkTag.Read", "Tasks.ReadWrite",
  "Calendars.ReadWrite", "MailboxSettings.ReadWrite", "ShortNotes.ReadWrite", "Notes.Create",
  "Notes.ReadWrite", "Contacts.ReadWrite", "Sites.ReadWrite.All", "ChatMessage.Send",
  "ChannelMessage.Send", "Chat.ReadWrite",
]);

// Examples are search hints, never an access check or a list of allowed routes.
// Each entry uses one typical delegated scope. Graph evaluates actual permissions.
type Example = readonly [area: string, method: string, path: string, scope: string, summary: string];
const examples: readonly Example[] = [
  ["mail", "GET", "/me/messages", "Mail.Read", "List or search mail. Use $select, $search, $filter and $top."],
  ["mail", "GET", "/me/mailFolders/{folderId}/messages", "Mail.Read", "List messages in a folder. Use inbox or sentitems for built-in folders."],
  ["mail", "GET", "/me/messages/{messageId}", "Mail.Read", "Read a message. Prefer outlook.body-content-type=\"text\" for plain text."],
  ["mail", "GET", "/me/messages/{messageId}/attachments", "Mail.Read", "List message attachments."],
  ["mail", "POST", "/me/messages", "Mail.ReadWrite", "Create a draft with subject, body and toRecipients."],
  ["mail", "POST", "/me/sendMail", "Mail.Send", "Send immediately. Pass message with subject, body and toRecipients."],
  ["mail", "POST", "/me/messages/{messageId}/reply", "Mail.Send", "Reply immediately with a comment."],
  ["mail", "PATCH", "/me/messages/{messageId}", "Mail.ReadWrite", "Update a message, for example isRead or categories."],
  ["calendar", "GET", "/me/calendars", "Calendars.ReadBasic", "List calendars."],
  ["calendar", "GET", "/me/calendarView", "Calendars.Read", "List events including occurrences. Supply startDateTime and endDateTime with offsets."],
  ["calendar", "POST", "/me/calendar/getSchedule", "Calendars.Read", "Check free/busy with schedules, startTime and endTime."],
  ["calendar", "POST", "/me/events", "Calendars.ReadWrite", "Create an event. Set subject, start and end. Attendees receive invitations."],
  ["calendar", "PATCH", "/me/events/{eventId}", "Calendars.ReadWrite", "Update an event. Attendees may receive updates."],
  ["people", "GET", "/me", "User.Read", "Read your signed-in user profile."],
  ["people", "GET", "/me/contacts", "Contacts.Read", "List Outlook contacts."],
  ["people", "GET", "/me/people", "People.Read", "Find people you work with. Use $search for a name."],
  ["people", "GET", "/users", "User.ReadBasic.All", "Find directory users with $filter and $select."],
  ["people", "POST", "/me/contacts", "Contacts.ReadWrite", "Create a contact with givenName, surname and emailAddresses."],
  ["tasks", "GET", "/me/todo/lists", "Tasks.Read", "List Microsoft To Do task lists."],
  ["tasks", "GET", "/me/todo/lists/{listId}/tasks", "Tasks.Read", "List tasks in To Do."],
  ["tasks", "POST", "/me/todo/lists/{listId}/tasks", "Tasks.ReadWrite", "Create a To Do task with a title."],
  ["tasks", "GET", "/me/planner/tasks", "Tasks.Read", "List Planner tasks assigned to you."],
  ["tasks", "PATCH", "/planner/tasks/{taskId}", "Tasks.ReadWrite", "Update a Planner task using If-Match with its current etag."],
  ["teams", "GET", "/me/joinedTeams", "Team.ReadBasic.All", "List joined Microsoft Teams."],
  ["teams", "GET", "/teams/{teamId}/channels", "Channel.ReadBasic.All", "List channels in a team."],
  ["teams", "GET", "/teams/{teamId}/channels/{channelId}/messages", "ChannelMessage.Read.All", "Read channel posts."],
  ["teams", "POST", "/teams/{teamId}/channels/{channelId}/messages", "ChannelMessage.Send", "Publish a channel message with body.content."],
  ["teams", "GET", "/me/chats", "Chat.ReadBasic", "List your chats."],
  ["teams", "GET", "/chats/{chatId}/messages", "Chat.Read", "Read chat messages."],
  ["teams", "POST", "/chats/{chatId}/messages", "ChatMessage.Send", "Send a chat message with body.content."],
  ["meetings", "GET", "/me/onlineMeetings", "OnlineMeetings.Read", "Find a Teams meeting with $filter on JoinWebUrl."],
  ["meetings", "GET", "/me/onlineMeetings/{meetingId}/attendanceReports", "OnlineMeetingArtifact.Read.All", "List attendance reports."],
  ["meetings", "GET", "/me/onlineMeetings/{meetingId}/transcripts", "OnlineMeetingTranscript.Read.All", "List meeting transcripts."],
  ["meetings", "GET", "/me/onlineMeetings/{meetingId}/recordings", "OnlineMeetingRecording.Read.All", "List meeting recordings."],
  ["files", "GET", "/me/drives", "Files.Read", "List OneDrive drives."],
  ["files", "GET", "/me/drive/root/children", "Files.Read", "List files and folders at the root of your OneDrive."],
  ["files", "GET", "/drives/{driveId}/items/{itemId}/children", "Files.Read", "List folder children in a selected drive."],
  ["files", "GET", "/drives/{driveId}/items/{itemId}", "Files.Read", "Read file metadata, including name and size."],
  ["files", "GET", "/drives/{driveId}/root/search(q='{text}')", "Files.Read", "Search a drive for files."],
  ["files", "PUT", "/drives/{driveId}/items/{itemId}/content", "Files.ReadWrite", "Replace a file. Use Content-Type text/plain and a string for text."],
  ["sharepoint", "GET", "/sites", "Sites.Read.All", "Search SharePoint sites using the search query parameter."],
  ["sharepoint", "GET", "/sites/{siteId}/drives", "Sites.Read.All", "List SharePoint document libraries."],
  ["sharepoint", "GET", "/sites/{siteId}/lists", "Sites.Read.All", "List site lists."],
  ["sharepoint", "GET", "/sites/{siteId}/lists/{listId}/items", "Sites.Read.All", "List items. Use $expand=fields for column values."],
  ["sharepoint", "POST", "/sites/{siteId}/lists/{listId}/items", "Sites.ReadWrite.All", "Create an item with a fields object."],
  ["excel", "GET", "/me/drive/items/{itemId}/workbook/worksheets", "Files.ReadWrite", "List Excel worksheets in a workbook."],
  ["excel", "GET", "/me/drive/items/{itemId}/workbook/worksheets/{sheetId}/range(address='{A1:B2}')", "Files.ReadWrite", "Read a worksheet range."],
  ["excel", "PATCH", "/me/drive/items/{itemId}/workbook/worksheets/{sheetId}/range(address='{A1:B2}')", "Files.ReadWrite", "Update cells with a two-dimensional values array."],
  ["excel", "GET", "/me/drive/items/{itemId}/workbook/tables", "Files.ReadWrite", "List tables in an Excel file."],
  ["onenote", "GET", "/me/onenote/notebooks", "Notes.Read", "List OneNote notebooks."],
  ["onenote", "GET", "/me/onenote/notebooks/{notebookId}/sections", "Notes.Read", "List sections in a notebook."],
  ["onenote", "GET", "/me/onenote/sections/{sectionId}/pages", "Notes.Read", "List pages in a section."],
  ["onenote", "GET", "/me/onenote/pages/{pageId}/content", "Notes.Read", "Read page HTML."],
  ["onenote", "POST", "/me/onenote/sections/{sectionId}/pages", "Notes.Create", "Create a page with Content-Type text/html and an HTML string."],
];

export function discover(query = "") {
  if (typeof query !== "string" || query.length > 256) throw new GraphError("invalid_arguments");
  const words = query.toLowerCase().trim().split(/\s+/);
  const version = words.some(word => word === "beta" || word.startsWith("/beta/")) ? "beta" : "v1.0";
  const results = [];
  for (const [area, method, route, scope, summary] of examples) {
    const path = "/" + version + route;
    const text = [area, method, path, scope, summary].join(" ").toLowerCase();
    if (words.every(word => text.includes(word))) results.push({ area, method, path, summary, scopes: [scope] });
  }
  return results;
}
