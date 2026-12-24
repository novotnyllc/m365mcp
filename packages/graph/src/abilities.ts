import type { GraphRequest } from "./transport.ts";
import { delegatedScopes, levelScopes, type LevelName } from "./scopes.ts";

// What a person can turn on and off. Together these hold every scope except User.Read, which only identifies them.
export const abilityScopes = Object.freeze({
  "mail.read": ["Mail.ReadBasic", "Mail.Read", "Mail.Read.Shared", "MailboxSettings.Read", "Group-Conversation.Read.All"],
  "mail.edit": ["Mail.ReadWrite"],
  "mail.send": ["Mail.Send"],
  "mail.settings": ["MailboxSettings.ReadWrite"],
  "calendar.read": ["Calendars.ReadBasic", "Calendars.Read", "Calendars.Read.Shared", "Place.Read.All"],
  "calendar.edit": ["Calendars.ReadWrite"],
  "files.read": ["Files.Read", "Sites.Read.All", "TermStore.Read.All"],
  "files.edit": ["Files.ReadWrite"],
  "files.sites": ["Sites.ReadWrite.All"],
  "teams.read": ["Team.ReadBasic.All", "TeamMember.Read.All", "Channel.ReadBasic.All", "ChannelMember.Read.All",
    "ChannelMessage.Read.All", "Chat.ReadBasic", "Chat.Read", "TeamsTab.Read.All", "TeamworkTag.Read", "Presence.Read", "Presence.Read.All"],
  "teams.send": ["ChatMessage.Send", "ChannelMessage.Send", "Chat.ReadWrite"],
  "meetings.read": ["OnlineMeetings.Read", "OnlineMeetingArtifact.Read.All", "OnlineMeetingRecording.Read.All",
    "OnlineMeetingTranscript.Read.All", "VirtualEvent.Read"],
  "tasks.read": ["Tasks.Read"],
  "tasks.edit": ["Tasks.ReadWrite"],
  "contacts.read": ["Contacts.Read", "Contacts.Read.Shared"],
  "contacts.edit": ["Contacts.ReadWrite"],
  "notes.read": ["Notes.Read", "Notes.Read.All", "ShortNotes.Read"],
  "notes.edit": ["Notes.ReadWrite", "Notes.Create", "ShortNotes.ReadWrite"],
  "people.read": ["User.ReadBasic.All", "User.Read.All", "People.Read", "ProfilePhoto.Read.All", "GroupMember.Read.All"],
});
export type Ability = keyof typeof abilityScopes;
export const abilities = Object.keys(abilityScopes) as Ability[];

export const scopesFor = (selected: readonly Ability[]) =>
  delegatedScopes.filter(scope => scope === "User.Read" || selected.some(ability => abilityScopes[ability].includes(scope)));
// The least powerful Microsoft application that covers the selection.
export const levelFor = (selected: readonly Ability[]) => (Object.keys(levelScopes) as LevelName[])
  .find(level => scopesFor(selected).every(scope => levelScopes[level].includes(scope)))!;

const roots: Record<string, string> = {};
for (const [service, names] of Object.entries({
  mail: "messages mailfolders sendmail mailboxsettings inferenceclassification getmailtips threads conversations outlook mastercategories translateexchangeids",
  calendar: "workhoursandlocations calendar calendars calendargroups calendarview events event findmeetingtimes findmeetinglocations findrooms findroomlists reminderview places",
  files: "drive drives shares sites followedsites insights termstore filesfolder",
  teams: "chats teams team joinedteams teamwork presence presences getpresencesbyuserid",
  meetings: "onlinemeetings virtualevents",
  tasks: "todo planner tasks taskfolders taskgroups",
  contacts: "contacts contactfolders distributionlists",
  notes: "onenote notes",
  people: "people createdbyuser lastmodifiedbyuser sponsors sponsorof manager directreports transitivereports memberof transitivememberof members transitivemembers owners ownedobjects createdobjects checkmembergroups checkmemberobjects getmembergroups getmemberobjects",
})) for (const name of names.split(" ")) roots[name] = service;

// Names inside a service that lead to another one. Elsewhere the same words are part of the service itself.
const crossings: Record<string, RegExp> = {
  mail: /^(?:event|calendar|calendars|events)$/, calendar: /^(?:onlinemeetings)$/, files: /^(?:onenote)$/,
  teams: /^(?:filesfolder|drive|drives|onenote|planner|sites|calendar|events|onlinemeetings)$/, people: /./, self: /./,
};
// What a change needs when it also reaches into another service.
const strongest: Record<string, Ability> = {
  mail: "mail.send", calendar: "calendar.edit", files: "files.sites", teams: "teams.send", meetings: "meetings.read",
  tasks: "tasks.edit", contacts: "contacts.edit", notes: "notes.edit", people: "people.read",
};
const searches: Record<string, Ability> = {
  message: "mail.read", event: "calendar.read", driveitem: "files.read", listitem: "files.read", list: "files.read",
  site: "files.read", drive: "files.read", chatmessage: "teams.read", person: "people.read",
};
// A group or person reached from another service leads on to everything they own.
const others = /^(?:group|user|owners?|createdbyuser|lastmodifiedbyuser)$/;
const own = /^(?:photos?|profile|licensedetails|\$value)$/;

function fields(value: unknown, name: string): unknown[] {
  return value && typeof value === "object" && !Array.isArray(value)
    ? Object.entries(value).filter(([key]) => key.toLowerCase() === name).map(([, item]) => item) : [];
}

// The abilities a request needs, or undefined when its address is not recognized.
export function needs({ method = "GET", body }: Pick<GraphRequest, "method" | "body">, url: URL, prefer = ""): Ability[] | undefined {
  // File names between ":/" and ":" are not part of the route. A quoted key is the same as an ID segment, and other arguments name no service.
  const route = decodeURIComponent(url.pathname).toLowerCase().replace(/^([^:]*\/search)\(q='(?:[^']|'')*'\)/, "$1")
    .replace(/(\/(?:drives?|sites|shares|filesfolder)\b.*?):\/[^:]*(?::|$)/g, "$1")
    .replace(/\('(?:[^']|'')*'\)/g, "/id");
  // Anything Graph could read differently is not recognized. That includes a named key, which would shift the segments after it.
  if (/(?:^|\/)\.\.?(?:\/|$)|[%;\\]|:(?:\/|$)|\/(?:users|groups)\(/.test(route)) return undefined;
  const names = route.replace(/\((?:[^()']|'(?:[^']|'')*')*\)/g, "").split("/").filter(Boolean).slice(1).map(name => name.replace(/^microsoft\.graph\./, ""));
  if (names.some(name => /[()]/.test(name))) return undefined;
  const read = method === "GET";
  if (names[0] === "search") {
    const types = fields(body, "requests").flat().flatMap(item => {
      const found = fields(item, "entitytypes").flat();
      return found.length ? found : [undefined];
    }).map(type => typeof type === "string" && Object.hasOwn(searches, type.toLowerCase()) ? searches[type.toLowerCase()] : undefined);
    return names[1] === "query" && names.length === 2 && method === "POST" && types.length && types.every(type => type !== undefined) ? [...new Set(types)] : undefined;
  }
  const owner = names[0] === "me" ? 1 : names[0] === "users" || names[0] === "groups" ? 2
    : names[0] === "communications" || names[0] === "solutions" ? 1 : 0;
  const mine = names[0] === "me";
  let rest = names.slice(owner);
  let service: string | undefined;
  if (rest[0] === "settings") {
    service = rest[1] === "workhoursandlocations" ? "calendar" : mine ? "self" : "people";
  } else if (rest[0] === "outlook") {
    rest = rest.slice(1);
    service = /^task(?:s|folders|groups)$/.test(rest[0] ?? "") ? "tasks" : rest[0] === "mastercategories" ? "mail"
      : read && rest[0]?.startsWith("supported") ? "self" : undefined;
  } else if (owner === 0 && rest[0] === "contacts") service = "people";
  else if (owner === 0 && (rest[0] === "organization" || rest[0] === "directoryobjects")) service = rest[0] === "organization" ? "self" : "people";
  else if (!rest.length || own.test(rest[0]!)) service = mine ? "self" : /^(?:users|groups)$/.test(names[0] ?? "") ? "people" : undefined;
  else if (names[0] === "users" && !read && rest[0] === "delta") service = undefined;
  else if (/^(?:users|groups)$/.test(names[0] ?? "") && /^delta$/.test(names[1] ?? "")) service = "people";
  else service = Object.hasOwn(roots, rest[0]!) ? roots[rest[0]!] : undefined;
  if (!service) return undefined;

  // Selecting or expanding a property can return another service's data with it.
  if ([...url.searchParams].some(([key, value]) => /^\$?expand$/i.test(key) && /(?:^|,)\s*\*/.test(value))) return undefined;
  const included = [...url.searchParams].filter(([key]) => /^\$?(?:expand|select)$/i.test(key))
    .flatMap(([key, value]) => /select/i.test(key) && !/^(?:self|people)$/.test(service!) && !rest.some(name => others.test(name)) ? [] : value.toLowerCase().match(/[a-z]\w*/g) ?? []);
  const linked = [...rest.slice(1), ...included];
  const crossing = linked.some(name => others.test(name)) ? /./ : crossings[service];
  const found = linked.filter(name => crossing?.test(name) && Object.hasOwn(roots, name))
    .map(name => roots[name]!).filter(other => other !== service).map(other => read ? other + ".read" as Ability : strongest[other]!);
  if (service === "self") return read ? found : undefined;

  const last = names.at(-1)!;
  const has = (name: RegExp) => rest.some(item => name.test(item));
  const text = JSON.stringify(body) ?? "";
  const reads = /^(?:getmailtips|getschedule|findmeetingtimes|findmeetinglocations|getpresencesbyuserid|(?:check|get)member(?:groups|objects)|translateexchangeids|getbyids)$/;
  const change = (): Ability | undefined => {
    switch (service) {
      case "mail":
        if (has(/^(?:messagerules|mailboxsettings|mastercategories|inferenceclassification)$/)) return "mail.settings";
        if (has(/^eventmessage/)) found.push("calendar.edit");
        // Any other action may send.
        return has(/^(?:threads|conversations)$/) || (method === "POST" &&
          !/^(?:messages|mailfolders|childfolders|attachments|extensions|move|copy|createreply|createreplyall|createforward|createuploadsession|permanentdelete|markasjunk|markasnotjunk)$/.test(last))
          ? "mail.send" : "mail.edit";
      case "files":
        // Only /me/drive is certain to be the person's own. A body can also name another drive, and text outside an upload could hide one.
        return rest[0] === "drive" && (mine || owner === 0) && !has(others) && (typeof body !== "string" || method === "PUT") &&
          !/"(?:driveid|siteid|sharepointids|listid)":|"path":"(?!\/(?:me\/)?drive\/root)/i.test(text) ? "files.edit" : "files.sites";
      case "teams": return "teams.send";
      case "calendar": case "tasks": case "contacts": case "notes": return (service + ".edit") as Ability;
      default: return undefined;
    }
  };
  const main = read || (method === "POST" && reads.test(last)) ? (service + ".read") as Ability : change();
  if (!main) return undefined;
  if (read && /redeemSharingLink/i.test(prefer)) found.push("files.edit");
  return [...new Set([main, ...found])];
}
