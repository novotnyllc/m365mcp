import assert from "node:assert/strict";
import { changes, unreadAfter } from "../../../packages/graph/src/changes/teams.ts";
import { scheduleReads } from "../../../packages/graph/src/reads/teams-schedule.ts";
import { channelRosterReads, familyTeamsReads, heldTeamsReads, pendingTeamsReads, reads } from "../../../packages/graph/src/reads/teams.ts";
import type { Area, Family, Rule, Source } from "../families.ts";
import type { Resolution, SiblingProof, Transport } from "../resolution.ts";

// Index review questions by complete method and path shape. Only parameter names
// disappear here. The compiler retains each original source, including its inputs.
type Intent = Pick<Family, "target" | "task" | "effect">;
type Index = Map<string, Intent>;

function surface(index: Index, prefix: string, target: string) {
  function add(method: string, path: string, task: string, effect: string, destination = target) {
    const key = method + " " + prefix + path;
    assert(!index.has(key), "duplicate Teams route " + key);
    index.set(key, { task, effect, target: destination });
  }
  function get(path: string, task: string) { add("GET", path, task, "read"); }
  function post(path: string, task: string, effect: string, destination = target) {
    add("POST", path, task, effect, destination);
  }
  function list(path: string, name: string) {
    get(path, "list " + name);
    get(path + "/$count", "count " + name);
  }
  function item(path: string, name: string) {
    get(path, "get " + name);
    add("PATCH", path, "update " + name, "write");
    add("DELETE", path, "delete " + name, "delete");
  }
  function collection(path: string, name: string, plural = name + "s") {
    list(path, plural);
    post(path, "create " + name, "create");
    item(path + "/{}", name);
  }
  function bytes(path: string, name: string) {
    get(path, "download " + name);
    add("PUT", path, "replace " + name, "replace");
    add("DELETE", path, "delete " + name, "delete");
  }
  function child(path: string, name: string): Surface {
    return surface(index, prefix + path, target + " / " + name);
  }
  return { target, add, get, post, list, item, collection, bytes, child };
}
type Surface = ReturnType<typeof surface>;

const requests = {
  offerShiftRequests: "shift offer", openShiftChangeRequests: "open shift change request",
  swapShiftsChangeRequests: "shift swap request", timeOffRequests: "time off request",
};

// Evidence applies only to the request documented on the named page. In
// particular, generated navigation and parenthesized export functions stay open.
const appOnly = "The permissions table supports application access only.";
const administrator = "The delegated action requires a tenant or Teams administrator.";
const inventory = "Organization-wide inventory is outside user-context Teams tasks.";
const integration = "Workforce integration administration is outside user scheduling.";
const exclusions = new Map<string, [string, string]>([
  ["GET /teams", ["teams-list", inventory]],
  ["GET /teamwork/deletedTeams", ["teamwork-list-deletedteams", inventory]],
  ["DELETE /chats/{}", ["chat-delete", administrator]],
  ["POST /teamwork/deletedChats/{}/undoDelete", ["deletedchat-undodelete", administrator]],
  ["POST /chats/{}/startMigration", ["chat-startmigration", appOnly]],
  ["POST /chats/{}/completeMigration", ["chat-completemigration", appOnly]],
  ["POST /teams/{}/completeMigration", ["team-completemigration", appOnly]],
  ["POST /teams/{}/channels/{}/startMigration", ["channel-startmigration", appOnly]],
  ["POST /teams/{}/channels/{}/completeMigration", ["channel-completemigration", appOnly]],
  ["POST /teams/{}/channels/{}/tags/{}/members", ["teamworkchanneltag-post-members", appOnly]],
  ["POST /teams/{}/tags/{}/members", ["teamworktagmember-post", appOnly]],
  ["POST /teams/{}/schedule/timeCards/{}/confirmForUser", ["timecard-confirmforuser", appOnly]],
  ["GET /teams/{}/channels/getAllMessages", ["channel-getallmessages", appOnly]],
  ["GET /teams/{}/channels/getAllRetainedMessages", ["channel-getallretainedmessages", appOnly]],
  ["GET /teamwork/deletedTeams/{}/channels/getAllMessages", ["deletedteam-getallmessages", appOnly]],
  ["GET /users/{}/chats/getAllMessages", ["chats-getallmessages", appOnly]],
  ["GET /users/{}/chats/getAllMessages/delta", ["chatmessage-delta", appOnly]],
  ["GET /users/{}/chats/getAllRetainedMessages", ["chat-getallretainedmessages", appOnly]],
  ["GET /users/{}/teamwork/getAllTargetedMessages", ["userteamwork-getalltargetedmessages", appOnly]],
  ["GET /users/{}/teamwork/getAllRetainedTargetedMessages", ["userteamwork-getallretainedtargetedmessages", appOnly]],
  ["GET /teamwork/workforceIntegrations", ["workforceintegration-list", integration]],
  ["GET /teamwork/workforceIntegrations/{}", ["workforceintegration-get", integration]],
  ["POST /teamwork/workforceIntegrations", ["workforceintegration-post", integration]],
  ["PATCH /teamwork/workforceIntegrations/{}", ["workforceintegration-update", integration]],
  ["DELETE /teamwork/workforceIntegrations/{}", ["workforceintegration-delete", integration]],
]);

for (const path of Object.keys(requests)) {
  for (const action of ["approve", "decline"]) {
    exclusions.set("POST /teams/{}/schedule/" + path + "/{}/" + action + "ForUser",
      ["schedulechangerequest-" + action + "foruser", appOnly]);
  }
}

function decide(row: Source, key: string, intent: Intent): Family {
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  const exclusion = exclusions.get(key);
  if (exclusion && pages.includes(exclusion[0])) {
    return { ...intent, status: "excluded", evidence: exclusion[0], reason: exclusion[1] };
  }
  let reason;
  if (row.kind === "documentation") {
    reason = "Reconcile the documented verb, path and inputs with metadata before selecting a transport.";
  } else if (!pages.length) {
    reason = "No matching request documentation. Verify the target, effect and delegated support independently.";
  } else if (pages.includes("conversationmember-get") && row.version === "v1.0") {
    reason = "The combined member page cites an unlisted ChannelMember.ReadWrite. Verify the target-specific table.";
  } else if (key === "GET /users/{}/chats") {
    reason = "Delegated chat listing requires the selected user to be the signed-in user.";
  } else if (pages.includes("channel-get-filesfolder")) {
    reason = "The team-post and channel-post pages describe this GET as a possible SharePoint provisioning trigger.";
  } else if (pages.includes("channel-list-members") || pages.includes("channel-list-allmembers")) {
    reason = "Check channel membership and distinguish direct from inherited access across shared teams and tenants.";
  } else if (pages.includes("teamwork-determineifinteractionisallowed")) {
    reason = "This lookup creates audit records in the targeted users' tenants.";
  } else if (pages.includes("schedule-share")) {
    reason = "Confirm publication range and whether notifications target affected employees or the whole team.";
  } else if (pages.includes("chat-delete-targetedmessages") || pages.includes("userteamwork-deletetargetedmessage")) {
    reason = "The page describes administrator removal. Verify whether a user-context action exists.";
  } else if (intent.effect === "forward") {
    reason = "Bind one source message and one destination chat. Check source access and destination posting independently.";
  } else if (pages.includes("chatmessage-setreaction") || pages.includes("chatmessage-unsetreaction")) {
    reason = "Use the source-specific chat or channel permission table. Reactions require separate approval from posts.";
  } else if (intent.effect === "post" || intent.effect === "reply") {
    reason = "Verify audience, mentions, quoted content and attachment access before posting.";
  } else if (intent.effect === "membership" && key.includes("/channels/{}/members")) {
    reason = "Resolve channel type and roles. Direct member changes require a private or shared channel.";
  } else {
    reason = "Verify delegated permissions for this target and operation before selecting a transport.";
  }
  return { ...intent, status: "review", reason };
}

function rule(id: string, prefix: string, target: string, build: (root: Surface) => void,
  kind: Source["kind"] = "operation"): Rule {
  const index: Index = new Map();
  build(surface(index, prefix, target));
  return { id, classify(row) {
    if (row.kind !== kind || !row.path || !row.method) return;
    const key = row.method + " " + row.path.replace(/\{[\w-]*\}/g, "{}");
    const intent = index.get(key);
    if (intent) return decide(row, key, intent);
  } };
}

function presence(p: Surface) {
  p.item("", "presence");
  for (const [action, task] of Object.entries({
    clearAutomaticLocation: "clear automatic location", clearLocation: "clear location",
    setAutomaticLocation: "set automatic location", setManualLocation: "set manual location",
    clearPresence: "clear session presence", setPresence: "set session presence",
    clearUserPreferredPresence: "clear preferred presence", setUserPreferredPresence: "set preferred presence",
    setStatusMessage: "set status message",
  })) p.post("/" + action, task, "write");
}

function installations(s: Surface) {
  s.list("/installedApps", "installed apps");
  s.post("/installedApps", "install app", "install");
  s.get("/installedApps/{}", "get app installation");
  s.add("PATCH", "/installedApps/{}", "update app installation", "write");
  s.add("DELETE", "/installedApps/{}", "uninstall app", "uninstall");
  s.get("/installedApps/{}/teamsApp", "get installed app");
  s.get("/installedApps/{}/teamsAppDefinition", "get installed app definition");
}

function conversation(s: Surface) {
  installations(s);
  s.post("/installedApps/{}/upgrade", "upgrade installed app", "upgrade");
  s.collection("/operations", "asynchronous operation");
  s.list("/permissionGrants", "resource-specific permission grants");
  s.get("/permissionGrants/{}", "get permission grant");
  s.post("/permissionGrants", "grant app permission", "grant");
  s.add("PATCH", "/permissionGrants/{}", "change app permission", "grant");
  s.add("DELETE", "/permissionGrants/{}", "revoke app permission", "revoke");
  s.post("/sendActivityNotification", "send activity notification", "notify");
  s.post("/completeMigration", "complete message migration", "migration");
  members(s, "/members", "direct member");
}

function members(s: Surface, path: string, name: string) {
  const m = s.child(path, name + "s");
  m.list("", name + "s");
  m.get("/{}", "get " + name);
  m.post("", "add " + name, "membership");
  m.add("PATCH", "/{}", "change " + name + " role", "membership");
  m.add("DELETE", "/{}", "remove " + name, "membership");
  m.post("/add", "add multiple " + name + "s", "bulk membership");
  m.post("/remove", "remove multiple " + name + "s", "bulk membership");
}

function joinRequests(s: Surface) {
  s.list("/joinRequests", "join requests");
  s.get("/joinRequests/{}", "get join request");
  s.post("/joinRequests", "request membership", "membership");
  s.add("PATCH", "/joinRequests/{}", "change join request", "membership");
  s.add("DELETE", "/joinRequests/{}", "delete join request", "delete");
  s.post("/joinRequests/approve", "approve join requests", "bulk membership");
  s.post("/joinRequests/reject", "reject join requests", "bulk reject");
}

function tags(s: Surface) {
  s.collection("/tags", "mention tag");
  const t = s.child("/tags/{}/members", "mention tag");
  t.list("", "tag members");
  t.get("/{}", "get tag member");
  t.post("", "add tag member", "membership");
  t.add("PATCH", "/{}", "update tag member", "membership");
  t.add("DELETE", "/{}", "remove tag member", "membership");
}

function reactions(s: Surface) {
  s.post("/{}/setReaction", "set reaction", "react");
  s.post("/{}/unsetReaction", "remove reaction", "unreact");
}

function messages(s: Surface, kind: "chat" | "channel" | "targeted", forward: boolean) {
  for (const reply of [false, true]) {
    const m = reply ? s.child("/{}/replies", "thread replies") : s;
    const name = reply ? "reply" : kind + " message";
    m.list("", reply ? "replies" : name + "s");
    m.post("", "post " + name, reply ? "reply" : "post");
    m.item("/{}", name);
    m.collection("/{}/hostedContents", "hosted content item");
    m.bytes("/{}/hostedContents/{}/$value", "hosted content");
    if (!reply && kind === "targeted") continue;
    reactions(m);
    m.post("/{}/softDelete", "soft-delete " + name, "soft delete");
    m.post("/{}/undoSoftDelete", "restore " + name, "restore");
    m.get("/delta()", "track changes to " + (reply ? "replies" : "messages"));
    m.post("/replyWithQuote", "reply with quoted content", "reply");
    if (forward) m.post("/forwardToChat", "forward " + name + " to chat", "forward", m.target + " to destination chat");
  }
}

function messaging(s: Surface) {
  s.collection("/tabs", "tab");
  s.get("/tabs/{}/teamsApp", "get tab app");
  s.post("/startMigration", "start message migration", "migration");
}

function chats(c: Surface) {
  c.list("", "chats");
  c.post("", "create chat with participants", "membership");
  c.get("/{}", "get chat");
  c.add("PATCH", "/{}", "update chat", "write");
  c.add("DELETE", "/{}", "soft-delete chat", "soft delete");
  c.get("/allMessages()", "read messages across chats");
  c.get("/getAllMessages()", "export messages across chats");
  c.get("/getAllRetainedMessages()", "export retained chat messages");
  const s = c.child("/{}", "selected chat");
  conversation(s);
  messaging(s);
  s.item("/lastMessagePreview", "last message preview");
  s.list("/pinnedMessages", "pinned messages");
  s.post("/pinnedMessages", "pin message", "pin");
  s.get("/pinnedMessages/{}", "get message pin");
  s.add("PATCH", "/pinnedMessages/{}", "update message pin", "pin");
  s.add("DELETE", "/pinnedMessages/{}", "unpin message", "unpin");
  s.get("/pinnedMessages/{}/message", "get pinned message content");
  s.post("/removeAllAccessForUser", "remove all chat access for user", "revoke");
  s.post("/hideForUser", "hide chat for user", "hide");
  s.post("/unhideForUser", "unhide chat for user", "unhide");
  s.post("/markChatReadForUser", "mark chat read for user", "write");
  s.post("/markChatUnreadForUser", "mark chat unread for user", "write");
  messages(s.child("/messages", "chat messages"), "chat", true);
  messages(s.child("/targetedMessages", "targeted messages"), "targeted", true);
}

function archive(s: Surface) {
  s.post("/archive", "archive", "archive");
  s.post("/unarchive", "unarchive", "restore");
}

// Only the standalone definition and deleted-team branches contain these
// generated Planner paths. They provide no evidence of access to a live plan.
function planner(s: Surface) {
  s.item("", "channel Planner settings");
  s.list("/plans_v2", "v2 plans");
  s.get("/plans_v2/{}", "get v2 plan");
  s.collection("/plans", "plan");
  s.get("/plans/delta()", "track plan changes");
  const plan = s.child("/plans/{}", "plan");
  archive(plan);
  plan.item("/details", "plan details");
  plan.collection("/historyItems", "history item");
  plan.list("/goals", "goals");
  plan.get("/goals/{}", "get goal");
  plan.post("/extendExpiry", "extend plan expiry", "write");
  plan.post("/moveToContainer", "move plan to another container", "move");
  plan.get("/getUsageRights()", "get plan usage rights");
  plan.collection("/buckets", "bucket");
  plan.get("/buckets/delta()", "track bucket changes");
  for (const parent of [plan, plan.child("/buckets/{}", "bucket")]) {
    parent.collection("/tasks", "task");
    parent.get("/tasks/delta()", "track task changes");
    const t = parent.child("/tasks/{}", "task");
    t.item("/details", "task details");
    t.item("/assignedToTaskBoardFormat", "assignee board format");
    t.item("/bucketTaskBoardFormat", "bucket board format");
    t.item("/progressTaskBoardFormat", "progress board format");
    const m = t.child("/messages", "task messages");
    m.list("", "task messages");
    m.post("", "post task message", "post");
    m.item("/{}", "task message");
    reactions(m);
  }
}

type TeamKind = "team" | "group" | "joined" | "template" | "definition" | "deleted";

function channel(s: Surface, kind: TeamKind) {
  s.item("", "channel");
  archive(s);
  messaging(s);
  s.post("/completeMigration", "complete channel migration", "migration");
  s.post("/provisionEmail", "provision channel email address", "provision");
  s.post("/removeEmail", "remove channel email address", "delete");
  s.get("/doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')",
    "check channel access for user and tenant");
  s.add("GET", "/filesFolder", "get channel files folder", "read with possible provisioning");
  s.bytes("/filesFolder/content", "channel folder content");
  s.list("/enabledApps", "enabled apps");
  s.get("/enabledApps/{}", "get enabled app");
  members(s, "/members", "direct channel member");
  members(s, "/allMembers", "direct or indirect channel member");
  const shared = s.child("/sharedWithTeams", "team receiving channel share");
  shared.list("", "teams sharing this channel");
  shared.get("/{}", "get channel sharing relationship");
  shared.post("", "share channel with team", "share");
  shared.add("PATCH", "/{}", "change channel sharing", "share");
  shared.add("DELETE", "/{}", "stop sharing channel with team", "unshare");
  shared.get("/{}/team", "get recipient team");
  shared.list("/{}/allowedMembers", "allowed members of recipient team");
  shared.get("/{}/allowedMembers/{}", "get allowed member of recipient team");
  messages(s.child("/messages", "channel posts"), "channel", kind !== "joined");
  if (kind !== "joined") {
    s.bytes("/filesFolder/contentStream", "channel folder content stream");
    members(s, "/joinedUsers", "joined user");
    joinRequests(s);
    tags(s);
  }
  if (kind === "definition" || kind === "deleted") planner(s.child("/planner", "channel Planner"));
}

const records = {
  dayNotes: "day note", openShifts: "open shift", schedulingGroups: "scheduling group", shifts: "shift",
  timeCards: "time card", timeOffReasons: "time off reason", timesOff: "time off entry",
};

function schedule(s: Surface, joined: boolean) {
  s.get("", "get schedule");
  s.add("PUT", "", "create or replace schedule", "replace");
  s.add("DELETE", "", "delete schedule", "delete");
  s.post("/share", "publish schedule and notify affected members or team", "share and notify");
  for (const [path, name] of Object.entries(records)) {
    s.collection("/" + path, name, path === "timesOff" ? "time off entries" : name + "s");
  }
  for (const [path, name] of Object.entries(requests)) {
    s.list("/" + path, name + "s");
    s.post("/" + path, "submit " + name, "request");
    s.item("/" + path + "/{}", name);
  }
  s.post("/timeCards/clockIn", "clock in", "clock in");
  s.post("/timeCards/{}/clockOut", "clock out", "clock out");
  s.post("/timeCards/{}/confirm", "confirm time card", "confirm");
  s.post("/timeCards/{}/startBreak", "start break", "start break");
  s.post("/timeCards/{}/endBreak", "end break", "end break");
  if (!joined) {
    s.post("/timeCards/{}/confirmForUser", "confirm time card for user", "confirm for user");
    s.collection("/shiftsRoleDefinitions", "Shifts role definition");
  }
}

function team(s: Surface, kind: TeamKind) {
  if (kind === "group") {
    s.get("", "get group team");
    s.add("PUT", "", "create team from group", "create");
    s.add("DELETE", "", "delete group team", "delete");
  } else {
    s.item("", kind === "joined" ? "joined team" : kind === "team" ? "team" : "template team definition");
  }
  conversation(s);
  archive(s);
  tags(s);
  s.post("/clone", "clone team", "clone");
  s.get("/group", "get underlying group");
  s.list("/group/serviceProvisioningErrors", "group provisioning errors");
  s.get("/template", "get team template");
  s.get("/photo", "get team photo metadata");
  s.add("PATCH", "/photo", "update team photo", "write");
  s.bytes("/photo/$value", "team photo");
  const all = s.child("/allChannels", "hosted and incoming channels");
  all.list("", "hosted and incoming channels");
  all.get("/{}", "get hosted or incoming channel");
  const incoming = s.child("/incomingChannels", "incoming shared channels");
  incoming.list("", "incoming shared channels");
  incoming.get("/{}", "get incoming shared channel");
  if (kind !== "joined") {
    joinRequests(s);
    s.get("/templateDefinition", "get template definition");
    s.list("/owners", "team owners");
    s.get("/owners/{}", "get owner by ID");
    s.get("/owners(userPrincipalName='{}')", "get owner by principal name");
    const owner = s.child("/owners/{}", "selected team owner");
    owner.get("/mailboxSettings", "get owner mailbox settings");
    owner.add("PATCH", "/mailboxSettings", "change owner mailbox settings", "write");
    owner.list("/serviceProvisioningErrors", "owner provisioning errors");
  }
  channels(s, kind);
  channel(s.child("/primaryChannel", "primary channel"), kind);
  schedule(s.child("/schedule", "team schedule"), kind === "joined");
}

function channels(s: Surface, kind: TeamKind) {
  s.list("/channels", "hosted channels");
  s.post("/channels", "create channel with initial membership", "create with membership");
  s.get("/channels/getAllMessages()", "export channel messages");
  s.get("/channels/getAllRetainedMessages()", "export retained channel messages");
  if (kind !== "joined") s.get("/channels/allMessages()", "read messages across channels");
  channel(s.child("/channels/{}", "selected channel"), kind);
}

function personal(s: Surface) {
  presence(s.child("/presence", "presence"));
  chats(s.child("/chats", "chats"));
  const joined = s.child("/joinedTeams", "directly joined teams");
  joined.list("", "directly joined teams");
  joined.post("", "create joined team relationship", "membership");
  joined.get("/getAllMessages()", "export messages across joined teams");
  team(joined.child("/{}", "joined team"), "joined");
  const u = s.child("/teamwork", "user teamwork");
  u.item("", "user teamwork settings");
  const associated = u.child("/associatedTeams", "associated teams including shared channel hosts");
  associated.collection("", "team association");
  associated.get("/{}/team", "get associated team");
  u.post("/deleteTargetedMessage", "delete targeted channel message", "delete");
  u.get("/getAllTargetedMessages()", "export targeted messages");
  u.get("/getAllRetainedTargetedMessages()", "export retained targeted messages");
  u.post("/sendActivityNotification", "send user activity notification", "notify");
  installations(u);
  u.get("/installedApps/{}/chat", "get chat for installed app");
  u.collection("/sections", "chat section");
  u.post("/sections/reorder", "reorder chat sections", "reorder");
  u.collection("/sections/{}/items", "chat section item");
  u.post("/sections/{}/items/reorder", "reorder section items", "reorder");
  u.post("/sections/{}/items/{}/move", "move item between sections", "move");
}

function organization(s: Surface) {
  s.get("", "get organization Teams settings");
  s.add("PATCH", "", "update organization Teams settings", "write");
  s.post("/determineIfInteractionIsAllowed", "check allowed interaction with specified users", "read");
  s.post("/sendActivityNotificationToRecipients", "notify multiple activity feed recipients", "bulk notify");
  s.collection("/workforceIntegrations", "workforce integration");
  s.collection("/deletedChats", "deleted chat");
  s.post("/deletedChats/{}/undoDelete", "restore deleted chat", "restore");
  s.collection("/deletedTeams", "deleted team");
  s.get("/deletedTeams/getAllMessages()", "export messages across deleted teams");
  channels(s.child("/deletedTeams/{}", "deleted team"), "deleted");
  s.item("/messaging", "organization messaging settings");
  s.collection("/messaging/customEmojis", "custom emoji");
  s.item("/messaging/customEmojis(displayName='{}')", "custom emoji by display name");
  s.bytes("/messaging/customEmojis/{}/$value", "custom emoji image");
  s.collection("/teamTemplates", "team template");
  s.collection("/teamTemplates/{}/definitions", "template definition");
  team(s.child("/teamTemplates/{}/definitions/{}/teamDefinition", "template version team"), "template");
}

// Keep the literal documented spellings separate, including the singular
// /team and parenthesized (team-id) examples. Neither is a transport repair.
function gaps(root: Surface) {
  const s = root.child("/teams/{}", "selected team");
  s.post("/channels/{}/enabledApps/$ref", "enable app in private or shared channel", "enable");
  s.add("DELETE", "/channels/{}/enabledApps/{}/$ref", "disable app in channel", "disable");
  s.add("DELETE", "/incomingChannels/{}/$ref", "disconnect incoming channel", "unshare");
  s.get("/channels/getAllMessages", "export channel messages");
  s.get("/channels/getAllRetainedMessages", "export retained channel messages");
  root.get("/teamwork/deletedTeams/{}/channels/getAllMessages", "export deleted team channel messages");
  const user = root.child("/users/{}", "selected user");
  user.get("/chats/getAllMessages", "export messages across chats");
  user.get("/chats/getAllMessages/delta", "track changes across all chat messages");
  user.get("/chats/getAllRetainedMessages", "export retained chat messages");
  user.get("/teamwork/getAllTargetedMessages", "export targeted messages");
  user.get("/teamwork/getAllRetainedTargetedMessages", "export retained targeted messages");
  user.post("/teamwork/installedApps/{}/upgrade", "upgrade installed app", "upgrade");
  const edits = root.child("/teams/(team-id)/channels/{}/messages/{}", "channel with ambiguous team selector");
  edits.add("PATCH", "", "edit channel post", "write");
  edits.add("PATCH", "/replies/{}", "edit channel reply", "write");
  const role = root.child("/team/{}/schedule/shiftsRoleDefinitions/{}", "singular team schedule");
  role.get("", "get Shifts role definition");
  role.add("PATCH", "", "change Shifts role definition", "write");
  for (const selector of [root.child("/me", "signed-in user"), user]) {
    selector.get("/joinedTeams/getOpenShifts", "list open shifts across joined teams");
    selector.get("/joinedTeams/getShifts", "list shifts across joined teams");
    selector.get("/joinedTeams/getTimesOff", "list time off across joined teams");
  }
  const schedule = s.child("/schedule", "team schedule");
  for (const [path, name] of Object.entries(records)) {
    schedule.add("PUT", "/" + path + "/{}", "replace " + name, "replace");
    if (["openShifts", "shifts", "timesOff"].includes(path)) {
      schedule.post("/" + path + "/{}/stageForDeletion", "stage " + name + " for deletion", "stage deletion");
    }
  }
  for (const [path, name] of Object.entries(requests)) {
    const r = schedule.child("/" + path + "/{}", name);
    r.post("/approve", "approve " + name, "approve");
    r.post("/decline", "decline " + name, "decline");
    for (const action of ["approve", "decline"]) {
      r.post("/" + action + "ForUser", action + " " + name + " for user", action + " for user");
    }
  }
}

export const area: Area = { topic: "Teams", rules: [
  rule("chats", "/chats", "chats by direct route", chats),
  rule("communications", "/communications", "communications users", s => {
    s.post("/getPresencesByUserId", "look up presence for selected users", "read");
    s.list("/presences", "presences");
    s.post("/presences", "create presence", "create");
    presence(s.child("/presences/{}", "selected presence"));
  }),
  rule("own", "/me", "signed-in user", personal),
  rule("user", "/users/{}", "selected user", personal),
  rule("group", "/groups/{}/team", "group team", s => team(s, "group")),
  rule("teams", "/teams", "organization teams", s => {
    s.list("", "teams in organization");
    s.post("", "create team", "create");
    s.get("/allMessages()", "read messages across teams");
    s.get("/getAllMessages()", "export messages across teams");
    s.get("/getOpenShifts()", "list open shifts across teams");
    s.get("/getShifts()", "list shifts across teams");
    s.get("/getTimesOff()", "list time off across teams");
    team(s.child("/{}", "selected team"), "team");
  }),
  rule("organization", "/teamwork", "organization teamwork", organization),
  rule("templates", "", "standalone Teams templates", s => s.collection("/teamsTemplates", "team template")),
  rule("definition", "", "standalone template definition", s => {
    s.collection("/teamTemplateDefinition", "template definition");
    team(s.child("/teamTemplateDefinition/{}/teamDefinition", "template team"), "definition");
  }),
  rule("documentation", "", "documented request", gaps, "documentation"),
] };

// Only pairs checked against both request pages and both metadata pins belong
// here. A different navigation path or projection needs a separate decision.
function stable(operationId: string, reason: string, selector?: string) {
  const transport = [...reads, ...pendingTeamsReads, ...heldTeamsReads, ...familyTeamsReads].find(read =>
    read.transport.operationId === operationId && (!selector || read.transport.id === selector))?.transport;
  assert(transport && transport.version === "v1.0");
  const { id: transportId, method, path, scope, documentation, target, effect, authority, projection,
    paging, preconditions } = transport;
  const evidence = { transportId, method, path, scope, documentation, target, effect, authority,
    projection, paging, preconditions };
  return { ...evidence, kind: "selected", sourceId: "v1.0:" + operationId, version: "v1.0", reason } as const;
}

function preview(operationId: string, reason: string): Resolution {
  const read = [...familyTeamsReads, ...channelRosterReads].find(r => r.transport.operationId === operationId);
  assert(read?.transport.version === "beta");
  return { ...evidence(read.transport), kind: "selected", reason };
}

function pair(operationId: string, reason: string): Resolution[] {
  const selected = stable(operationId, reason);
  return [
    operationId === "teams.ListMembers" ? { ...selected, siblings: [stable(operationId,
      "Select a member by name with a separate protected handle under the joined team. The roster read cannot issue this handle.",
      "teams.members.select")] } : selected,
    { ...selected, kind: "alternate", sourceId: "beta:" + operationId, version: "beta",
      reason: "Both versions support the same delegated request for this projection. " + reason },
  ];
}

function signedInChats(version: "v1.0" | "beta"): Resolution {
  const reason = "The delegated user ID must be the signed-in user. Use /me/chats with the same bounded chat visibility projection and no user argument.";
  return { ...stable("me.ListChats", reason), kind: "alias", version, sourceId: version + ":users.ListChats",
    target: "users", path: "/users/{user-id}/chats" };
}

const lookupPurpose = new Map([
  ["teams.team.GetTeam", "Check the joined host team name and archive state."],
  ["teams.GetChannels", "Check the hosted channel identity, archive state and standard, private or shared audience."],
  ["chats.chat.GetChat", "Confirm the protected chat identity, type and topic."],
  ["chats.ListMembers", "Require a complete bounded participant list including the signed-in identity."],
  ["chats.GetMembers", "Check the mentioned participant against this chat roster."],
  ["teams.channels.GetMembers", "Resolve one direct member within the reviewed channel."],
  ["chats.GetMessages", "Verify this chat message, author, modification time and plain text."],
  ["teams.channels.GetMessages", "Verify this top-level channel post, author, modification time and plain text."],
  ["teams.channels.messages.GetReplies", "Verify the reply, parent post, author, modification time and plain text."],
]);

function evidence(t: Transport) {
  const { id: transportId, version, operationId, method, path, scope, documentation, target, effect, authority,
    projection, paging, preconditions } = t;
  return { transportId, sourceId: version + ":" + operationId, version, method, path, scope, documentation,
    target, effect, authority, projection, paging, preconditions };
}

function action(name: string, familyEffect: string, reason: string, mention?: string): Resolution {
  function proof(id: string, reason: string): SiblingProof {
    const change = [...changes, unreadAfter].find(c => c.operation.op === "teams." + id);
    assert(change);
    const preflights = change.preflights.map(t => {
      const purpose = lookupPurpose.get(t.operationId);
      assert(purpose);
      const destination = JSON.parse(t.preconditions).destination;
      const reason = id === "markUnreadAfter" && t.operationId === "chats.GetMessages"
        ? "Check the undeleted chat message and bind its creation timestamp without using its content."
        : id === "markUnreadAfter" && t.operationId === "chats.chat.GetChat"
        ? "Confirm the caller’s visible chat and current read position before moving the marker back."
        : (destination ? "Forward destination. " : "") + purpose;
      return { ...evidence(t), consumer: t.consumer, reason };
    });
    return { ...evidence(change.transport), kind: "selected", familyEffect, reason, preflights };
  }
  return { ...proof(name, reason), ...(mention && { siblings: [proof(mention,
    "The send route also supports a single member mention. Require separate authority, the underlying send right and a fresh member check.")] }) };
}

// A direct joined team is the only parent. Neither generated group navigation
// nor schedule templates establish an equivalent delegated route.
function scheduleProofs(): Resolution[] {
  return scheduleReads.flatMap(({ transport: t }): Resolution[] => {
    const proof = evidence(t);
    const { shifts } = JSON.parse(t.preconditions);
    const reason = "Use an existing schedule under a joined team. " +
      (shifts.owner ? "Require the signed-in user's " + shifts.owner + ". " : "") +
      (shifts.published ? "Require a published " + shifts.published + " and omit drafts. " : "") +
      (t.paging === "page" ? "Issue typed references on bounded pages." :
        t.operationId === "teams.GetSchedule" ? "Read only status and time zone." :
        "Match the selected ID from this team's collection.");
    const documentation = t.operationId === "teams.schedule.ListDayNotes" ? "daynote-list" :
      t.operationId === "teams.schedule.ListTimeCards" ? "timecard-list" : t.documentation;
    return [
      { ...proof, kind: "selected", reason },
      { ...proof, kind: "alternate", sourceId: "beta:" + t.operationId, version: "beta", documentation,
        reason: "The same fields, restrictions and delegated read are available in beta. " + reason },
    ];
  });
}

export const resolutions: readonly Resolution[] = [
  ...scheduleProofs(),
  ...pair("me.ListJoinedTeams",
    "Direct teams of the signed-in user supply team references, names and archive state without OData options."),
  ...pair("me.GetPresence",
    "The global endpoint returns the signed-in user's availability and activity in a single response."),
  ...pair("teams.ListMembers",
    "The joined team roster supports selecting names and roles with bounded pages."),
  ...pair("teams.GetMembers",
    "Resolve one direct membership under its joined team and selected roster reference. Omit query parameters and directory identifiers."),
  ...pair("users.ListJoinedTeams",
    "Read names and archive state for a verified chat participant in this tenant. The user row cannot issue joined-team references."),
  ...pair("users.GetChats",
    "Bind the user ID privately to the caller and the chat to their visibility list. Return type and dates without expanding other resources."),
  ...pair("users.chats.ListMembers",
    "The signed-in user and selected chat bind a queryless name picker. Both member pages allow the visibility list’s Chat.ReadBasic permission."),
  ...pair("users.chats.GetMembers",
    "Read names and roles with the same caller, chat and protected roster selection. No directory or mention targets."),
  ...pair("users.chats.ListMessages",
    "Only the caller’s own selected chat supports these bounded message pages. Check each chat ID before sealing message references."),
  ...pair("users.chats.GetMessages",
    "Use the chat permission table and the selected message under this caller and chat. Strip links and return text, dates, mention labels and attachment metadata."),
  ...pair("users.chats.messages.ListHostedContents",
    "Use the chat table and the caller’s selected chat and message. Issue sealed inline references without query options, links or media."),
  ...pair("users.chats.messages.GetHostedContents",
    "Check one protected item with the same caller, chat and message. The chat permission table covers metadata only here, without requesting the content stream."),
  ...pair("teams.ListChannels",
    "The joined team's visible hosted channels support selection of IDs, names and membership types without a page size."),
  ...pair("teams.GetPrimaryChannel",
    "The primary channel supports the same selected identity, name and membership type in one joined team."),
  ...pair("teams.ListIncomingChannels",
    "The recipient team can list incoming names and membership types without paging arguments or host identifiers."),
  ...pair("teams.channels.ListMembers",
    "The direct channel roster supports bounded name and role pages within one team and channel."),
  stable("teams.channels.ListAllMembers",
    "The stable roster displays names and roles without a selector or a page size."),
  preview("teams.channels.ListAllMembers",
    "The beta membership picker seals opaque direct or indirect IDs and a private user and tenant check in the host channel. Omit query options."),
  preview("teams.channels.GetAllMembers",
    "Check the beta membership ID, user and tenant within the same team and channel. No source URL or direct membership right is exposed."),
  ...pair("chats.chat.ListChat",
    "Delegated chat listing targets the signed-in user. Use bounded pages for chat references, types and timestamps."),
  ...pair("chats.ListMembers",
    "The signed-in user's chat reference scopes the participant names and roles. Neither version supports OData options."),
  ...pair("chats.ListMessages",
    "Both chat message lists support a page size and return the chat ID for verification before projecting types and times."),
  ...pair("teams.channels.ListMessages",
    "Top-level posts support bounded pages and identify the parent team and channel. Omit reply expansion and content."),
  ...pair("teams.channels.messages.ListReplies",
    "The channel reply route supports bounded pages with team, channel and post checks. Bot chat replies are distinct."),
  ...pair("teams.team.GetTeam",
    "Check one joined team by its protected ID and select only the name and archive status."),
  ...pair("teams.ListAllChannels",
    "Both channel collections support selecting names and membership types. Incoming channels confer no host references."),
  ...pair("teams.GetChannels",
    "Verify the selected hosted channel and return its membership type and archive status."),
  ...pair("teams.channels.GetMembers",
    "Only a direct membership from this channel can identify the requested member. The dedicated page disallows query options."),
  ...pair("teams.channels.ListSharedWithTeams",
    "Identify the host and other teams on this channel. Protect the sharing team ID within the original team and channel."),
  ...pair("teams.channels.GetSharedWithTeams",
    "Check a team on this particular share without query options or a new joined team reference."),
  ...pair("teams.channels.sharedWithTeams.ListAllowedMembers",
    "Both versions allow selecting names and roles for this sharing team, without a page size or a direct membership reference."),
  ...pair("chats.chat.GetChat",
    "Read the topic and signed-in user's current visibility for one chat without query options."),
  ...pair("chats.messages.ListHostedContents",
    "The chat permission table applies to this message. Seal each hosted ID and omit bytes and URLs."),
  ...pair("teams.channels.messages.ListHostedContents",
    "The channel permission table applies to a root post. Seal hosted IDs and omit bytes and URLs."),
  ...pair("teams.channels.messages.replies.ListHostedContents",
    "Require the selected reply within its original thread. The channel permission table covers hosted item metadata."),
  ...pair("chats.GetMembers",
    "Look up an exact member without query options and seal the user ID only for a verified participant in the signed-in tenant."),
  ...pair("communications.GetPresences",
    "Both versions document this distinct presence path for a user GUID. Match the protected participant reference and require organization presence permission."),
  preview("teams.channels.ListTags",
    "Require a hosted channel in a joined team and verify both IDs on every tag. The beta page supports bounded token paging."),
  preview("teams.channels.GetTags",
    "Bind the selected standard channel tag to both its channel and its host team. No tag from the team-wide roster is accepted."),
  preview("teams.channels.tags.ListMembers",
    "Use the channel tag's own member list, bounded by top and skiptoken. Seal only verified same-tenant people without issuing user references."),
  preview("teams.channels.tags.GetMembers",
    "Use the membership ID from the same team, channel and tag. Recheck the person and tenant before returning a display name."),
  preview("users.teamwork.ListSections",
    "Use the signed-in account only, without query parameters. Exclude system sections before issuing references, since their item lists are unsupported."),
  preview("users.teamwork.GetSections",
    "Verify one selected custom section under the signed-in account. Omit expanded items, section order and service annotations."),
  preview("users.teamwork.sections.ListItems",
    "List only types and timestamps from the caller’s selected custom section, without query options or transferable conversation handles."),
  ...pair("users.GetPresence",
    "Both versions require Presence.Read.All for another user. Require the participant proof and match the returned presence ID."),
  ...pair("chats.GetMessages",
    "Apply the chat permission table and check the chat and message IDs before extracting text, mentions and attachment metadata."),
  ...pair("teams.channels.GetMessages",
    "Use the channel permission table and verify the host, channel and top-level post before extracting bounded message text."),
  ...pair("teams.channels.messages.GetReplies",
    "Verify the reply in its exact channel thread. Both versions support reading this channel reply without OData options."),
  ...pair("me.ListChats",
    "The signed-in selector supports bounded pages of chat visibility and types without member or preview expansion."),
  signedInChats("v1.0"),
  signedInChats("beta"),
  ...pair("chats.ListPinnedMessages",
    "Each pin identifies a message in this chat. Use the unexpanded list without custom query options and seal the IDs."),
  ...pair("chats.ListTabs",
    "Select tab names for a protected chat. Do not expand app details or return the configuration."),
  ...pair("teams.channels.ListTabs",
    "Both versions support selecting names of tabs for a hosted channel without app configuration or URLs."),
  ...pair("me.GetChats",
    "A protected chat from the signed-in visibility list verifies its ID and returns only read position and visibility without query options."),
  ...pair("me.chats.ListMessages",
    "Use the signed-in chat selector with bounded pages. Verify the chat on each message before issuing a metadata reference."),
  ...pair("me.chats.GetMessages",
    "Match chat and message against the signed-in list before extracting bounded text, mention labels and attachment names and types."),
  ...pair("chats.messages.GetHostedContents",
    "The chat permission table supports one inline reference under this chat and message. No bytes, MIME type, URLs or query options."),
  ...pair("teams.channels.messages.GetHostedContents",
    "Use the channel permission table and one protected item under the exact team, channel and post. Only confirm its ID."),
  ...pair("teams.channels.messages.replies.GetHostedContents",
    "Use the channel permission table and bind all four parents of the selected inline reference. No chat replies or media retrieval."),
  ...pair("chats.GetTabs",
    "Select only the protected tab ID and current name in one chat without expanding app configuration."),
  ...pair("teams.channels.GetTabs",
    "Select the ID and name of a tab issued in this hosted channel without app expansion or URLs."),
  stable("teams.ListTags",
    "Only the stable page documents bounded $top. Match the joined team ID on each tag before issuing team-scoped references."),
  ...pair("teams.GetTags",
    "The tag and joined team must both match. Read the name and member count without query options."),
  stable("teams.tags.ListMembers",
    "Only the stable page documents bounded $top. Issue member references confined to the joined team and selected tag."),
  ...pair("teams.tags.GetMembers",
    "Read one tag member's display name with the entire team and tag chain, without exposing a directory or tenant ID."),
  ...pair("me.teamwork.ListAssociatedTeams",
    "The paired delegated request and SDK sample support /me only. Omit query options and return names without granting direct team membership."),
  ...pair("me.chats.ListMembers",
    "The HTTP and SDK samples use the signed-in chat list. Bind the chat to its visibility proof and return names and roles without query options."),
  ...pair("teams.team.channels.channel.doesUserHaveAccess",
    "Use the documented userId-only form with the verified caller ID and default tenant. Require a hosted channel from a joined team and return one Boolean."),
  ...pair("users.GetTeamwork",
    "Use only the signed-in account ID from the grant and read its Teams locale without query options, team identities or other settings."),
  action("markUnreadAfter", "write",
    "Move only the verified caller’s read position back to the exact creation time of a selected message. Omission or a moving latest-message target is never allowed."),
  action("hideChat", "hide", "Hide an existing visible chat for the signed-in participant only."),
  action("unhideChat", "unhide", "Restore a hidden chat in the signed-in participant's own list."),
  action("postChat", "post", "Send plain text to a reviewed existing chat.", "mentionChat"),
  action("postChannel", "post", "Post plain text in the selected hosted channel.", "mentionChannel"),
  action("replyChannel", "reply", "Reply under the reviewed channel post.", "mentionReply"),
  action("quoteChat", "reply", "Quote one message in its original chat using replyWithQuote."),
  action("reactChat", "react", "Set one reaction on the reviewed chat message."),
  action("reactPost", "react", "Set one reaction on the reviewed channel post."),
  action("reactReply", "react", "Set one reaction on the reviewed channel reply."),
  action("unreactChat", "unreact", "Remove the signed-in user's selected reaction from the chat message."),
  action("unreactPost", "unreact", "Remove the signed-in user's selected reaction from the channel post."),
  action("unreactReply", "unreact", "Remove the signed-in user's selected reaction from the channel reply."),
  action("forwardChat", "forward", "Only beta forwards one chat message into a separately reviewed chat."),
  action("forwardPost", "forward", "Only beta forwards one channel post into a separately reviewed chat."),
  action("forwardReply", "forward", "Only beta forwards one channel reply into a separately reviewed chat."),
];
