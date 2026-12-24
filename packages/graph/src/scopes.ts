const read = [
  "User.Read", "Mail.Read", "Calendars.ReadBasic", "Calendars.Read.Shared", "Calendars.Read",
  "MailboxSettings.Read", "Place.Read.All", "Files.Read", "ShortNotes.Read", "Mail.ReadBasic", "User.Read.All",
  "Mail.Read.Shared", "OnlineMeetings.Read", "OnlineMeetingArtifact.Read.All",
  "OnlineMeetingRecording.Read.All", "OnlineMeetingTranscript.Read.All", "Notes.Read", "Notes.Read.All",
  "User.ReadBasic.All", "Contacts.Read", "People.Read", "Sites.Read.All", "TermStore.Read.All", "Tasks.Read",
  "Team.ReadBasic.All", "Presence.Read", "TeamMember.Read.All", "Channel.ReadBasic.All",
  "ChannelMember.Read.All", "Chat.ReadBasic", "Chat.Read", "ChannelMessage.Read.All", "Presence.Read.All",
  "TeamsTab.Read.All", "VirtualEvent.Read", "ProfilePhoto.Read.All", "Contacts.Read.Shared",
  "GroupMember.Read.All", "Group-Conversation.Read.All", "TeamworkTag.Read",
];
const standard = [
  ...read,
  "Mail.ReadWrite", "Calendars.ReadWrite", "Files.ReadWrite", "Tasks.ReadWrite", "Contacts.ReadWrite",
  "Notes.ReadWrite", "Notes.Create", "ShortNotes.ReadWrite",
];
const elevated = [
  ...standard,
  "Mail.Send", "ChatMessage.Send", "ChannelMessage.Send", "Chat.ReadWrite", "MailboxSettings.ReadWrite",
  "Sites.ReadWrite.All",
];

// Each access level has its own Entra application with exactly these delegated permissions.
export const levelScopes = Object.freeze({ "read-only": read, standard, elevated });
export type LevelName = keyof typeof levelScopes;
export const delegatedScopes: readonly string[] = Object.freeze(elevated);
