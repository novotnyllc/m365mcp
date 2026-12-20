import assert from "node:assert/strict";
import { platformEvidence } from "./eligibility-platform.ts";
import { verifyRoutes } from "./eligibility-routes.ts";
import type { Evidence, Source } from "./families.ts";

const routes = new Map<string, string>();
const roots = [
  "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition",
  "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition",
];
type Activity = "plan" | "message" | "shared" | "teamJoin" | "channelJoin" | "shift" | "incoming" | "operation" | "files";
const activity = new Map<string, Activity>();
function add(task: Activity, parent: string, suffix: string, methods = "GET") {
  for (const root of roots) {
    for (const method of methods.split(" ")) {
      const key = method + " " + root + suffix;
      assert(!routes.has(key));
      routes.set(key, parent);
      activity.set(key, task);
    }
  }
}
function collection(task: Activity, parent: string, path: string, type: string, readOnly = false) {
  add(task, parent, path, readOnly ? "GET" : "GET POST");
  add(task, type + "CollectionResponse", path + "/$count");
  const item = path + "/{" + type + "-id}";
  add(task, parent, item, readOnly ? "GET" : "GET PATCH DELETE");
  return item;
}

function planner(path: string) {
  add("plan", "channel", path);
  collection("plan", "teamsChannelPlanner", path + "/plans_v2", "plan", true);
  const plan = collection("plan", "teamsChannelPlanner", path + "/plans", "plannerPlan");
  add("plan", "plannerPlanCollectionResponse", path + "/plans/delta()");
  for (const command of ["archive", "unarchive", "extendExpiry", "moveToContainer"]) {
    add("plan", "plannerPlan", plan + "/" + command, "POST");
  }
  add("plan", "plannerPlan", plan + "/getUsageRights()");
  add("plan", "plannerPlan", plan + "/details", "GET PATCH");
  collection("plan", "plannerPlan", plan + "/goals", "plannerGoal", true);
  collection("plan", "plannerPlan", plan + "/historyItems", "plannerHistoryItem", true);
  const bucket = collection("plan", "plannerPlan", plan + "/buckets", "plannerBucket");
  add("plan", "plannerBucketCollectionResponse", plan + "/buckets/delta()");
  for (const owner of [plan, bucket]) {
    const task = collection("plan", owner === plan ? "plannerPlan" : "plannerBucket", owner + "/tasks", "plannerTask");
    add("plan", "plannerTaskCollectionResponse", owner + "/tasks/delta()");
    for (const property of ["assignedToTaskBoardFormat", "bucketTaskBoardFormat", "progressTaskBoardFormat", "details"]) {
      add("plan", "plannerTask", task + "/" + property, "GET PATCH");
    }
    const message = collection("plan", "plannerTask", task + "/messages", "plannerTaskChatMessage");
    for (const reaction of ["setReaction", "unsetReaction"]) add("plan", "plannerTaskChatMessage", message + "/" + reaction, "POST");
  }
}

// Only activity on an already posted message. Keep potential initial template
// content, the layout, membership settings, channels, tabs and apps separate.
function postedMessage(path: string, id: string, owner: string) {
  const message = path + "/{" + id + "}";
  add("message", owner, message, "GET PATCH DELETE");
  for (const command of ["setReaction", "unsetReaction", "softDelete", "undoSoftDelete"]) {
    add("message", "chatMessage", message + "/" + command, "POST");
  }
  for (const command of ["forwardToChat", "replyWithQuote"]) {
    add("message", "chatMessageCollectionResponse", path + "/" + command, "POST");
  }
  add("message", "chatMessageCollectionResponse", path + "/delta()");
  const hosted = collection("message", "chatMessage", message + "/hostedContents", "chatMessageHostedContent");
  add("message", "chatMessageHostedContent", hosted + "/$value", "GET PUT DELETE");
  return message;
}

function joinRequests(channel: string) {
  const task = channel ? "channelJoin" : "teamJoin";
  const parent = channel ? "channel" : "team";
  collection(task, parent, channel + "/joinRequests", parent + "JoinRequest");
  for (const command of ["approve", "reject"]) {
    add(task, parent + "JoinRequestCollectionResponse", channel + "/joinRequests/" + command, "POST");
  }
}

for (const channel of ["/primaryChannel", "/channels/{channel-id}"]) {
  planner(channel + "/planner");
  const message = postedMessage(channel + "/messages", "chatMessage-id", "channel");
  const replies = message + "/replies";
  add("message", "chatMessage", replies, "GET POST");
  add("message", "chatMessageCollectionResponse", replies + "/$count");
  postedMessage(replies, "chatMessage-id1", "chatMessage");
  joinRequests(channel);
  const shared = collection("shared", "channel", channel + "/sharedWithTeams", "sharedWithChannelTeamInfo");
  collection("shared", "sharedWithChannelTeamInfo", shared + "/allowedMembers", "conversationMember", true);
  add("shared", "sharedWithChannelTeamInfo", shared + "/team");
  add("files", "channel", channel + "/filesFolder");
  for (const stream of ["content", "contentStream"]) add("files", "driveItem", channel + "/filesFolder/" + stream, "GET PUT DELETE");
}
joinRequests("");
collection("incoming", "team", "/incomingChannels", "channel", true);
collection("operation", "team", "/operations", "teamsAsyncOperation");
for (const type of ["offerShiftRequest", "openShiftChangeRequest", "swapShiftsChangeRequest", "timeOffRequest", "timeCard"]) {
  collection("shift", "schedule", "/schedule/" + type + "s", type);
}
add("shift", "timeCardCollectionResponse", "/schedule/timeCards/clockIn", "POST");
for (const command of ["clockOut", "startBreak", "endBreak", "confirm", "confirmForUser"]) {
  add("shift", "timeCard", "/schedule/timeCards/{timeCard-id}/" + command, "POST");
}
verifyRoutes(routes, "a78341c083a2aa1af6e627f82f1c5b02379308e1544f194347750d691d0c93b6");

export function documentedTemplateRequests(input: Evidence) {
  const requests = new Set<string>();
  for (const [page, entries] of input.apiRequests ?? []) {
    if (page.startsWith("beta:")) {
      for (const request of entries) {
        if (request.toLowerCase().includes("/teamdefinition/")) requests.add(request.toLowerCase());
      }
    }
  }
  return requests;
}

export function templateActivity(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  if (row.version !== "beta" || row.kind !== "operation") return;
  const key = row.method + " " + row.path;
  const task = activity.get(key);
  if (!task || row.scopes.length || row.documentation.length || !input.models || !input.resourcePages) return;
  if (documented.has(key.replace(/\{[\w-]+\}/g, "{}").toLowerCase())) return;
  // The two template roots are filed under different topics for Planner.
  const nested = row.path.startsWith("/teamwork/teamTemplates/");
  if (row.topic !== (task === "plan" && nested ? "Tasks" : "Teams")) return;
  const prefix = nested ? "teamwork.teamTemplates." : "teamTemplateDefinition.";
  if (!row.operationId.startsWith(prefix) || !row.operationId.includes(".teamDefinition.")) return;
  assert.equal(input.models.get(row.id)?.parent, "microsoft.graph." + routes.get(key), "review template owner " + row.id);
  const { resource, api, exclusion } = platformEvidence(input, row);
  resource("teamtemplatedefinition", "Generic representation of a team template definition",
    "Encoded64 of `templateId` + `audience` + `locale`", "|teamDefinition|[team](../resources/team.md)|");
  resource("teamstemplate", "even content that should be provisioned in a new team created using the template");
  resource("team", "Every team is associated with a [Microsoft 365 group]", "The group has the same ID as the team");
  api("teamtemplatedefinition-get-teamdefinition", "GET /teamwork/teamTemplates/{}/definitions/{}/teamDefinition", ["TeamTemplates.Read"]);
  const channel = "GET /teams/{}/channels/{}/";
  const reason = "The template definition identifies a template, audience and locale. It selects no provisioned team for ";
  switch (task) {
    case "plan":
      resource("channel", "Selective Planner services available to this channel. Currently, only shared channels are supported.");
      resource("teamschannelplanner", "objects owned by the Teams channel. Currently, only shared channels are supported.",
        "plans in the Planner Unified plans Graph API owned by the Teams channel.");
      api("teamschannelplanner-list-plans", channel + "planner/plans", ["Tasks.Read", "Tasks.ReadWrite"]);
      return exclusion(reason + "the Planner service owned by a shared channel.");
    case "message":
      resource("chatmessage", "IDs are unique within a chat/channel/reply-to-message", "If the message was sent in a channel");
      resource("channelidentity", "The identity of the team in which the message was posted.");
      api("channel-list-messages", channel + "messages", ["ChannelMessage.Read.All", "Group.Read.All", "Group.ReadWrite.All"]);
      return exclusion(reason + "activity tied to a posted channel message.");
    case "shared":
      resource("sharedwithchannelteaminfo", "The unique identifier for the [team](team.md).");
      api("sharedwithchannelteaminfo-list", channel + "sharedWithTeams", ["ChannelMember.Read.All", "ChannelMember.ReadWrite.All"]);
      return exclusion(reason + "cross-team channel sharing and access.");
    case "channelJoin":
      resource("channeljoinrequest", "pending request from a user to join a shared channel");
      api("channel-list-joinrequests", channel + "joinRequests", ["ChannelMember.Read.All", "ChannelMember.ReadWrite.All"]);
      return exclusion(reason + "a user's request to join a shared channel.");
    case "teamJoin":
      resource("teamjoinrequest", "pending request from a user to join a private", "Microsoft Entra object ID of the requester");
      api("team-list-joinrequests", "GET /teams/{}/joinRequests", ["TeamMember.Read.All", "TeamMember.ReadWrite.All"]);
      return exclusion(reason + "a user's request to join a private team.");
    case "shift":
      resource("team", "The schedule of shifts for this team.");
      resource("schedule", "The time cards in the schedule.", "The time off requests in the schedule.",
        "The offer requests for shifts", "The swap requests for shifts", "The open shift requests");
      api("schedule-get", "GET /teams/{}/schedule", ["Group.Read.All", "Group.ReadWrite.All", "Schedule.Read.All", "Schedule.ReadWrite.All"]);
      return exclusion(reason + "employee time cards or shift change requests.");
    case "incoming":
      resource("team", "List of [channels](../resources/channel.md) shared with the team.");
      api("team-list-incomingchannels", "GET /teams/{}/incomingChannels", ["Channel.ReadBasic.All", "ChannelSettings.Read.All", "ChannelSettings.ReadWrite.All"]);
      return exclusion(reason + "channels shared into an existing team.");
    case "operation":
      resource("team", "The async operations that ran or are running on this team.");
      resource("teamsasyncoperation", "ID of the object that's created or modified as result of this async operation");
      api("team-post", "POST /teams", ["Directory.ReadWrite.All", "Group.ReadWrite.All", "Team.Create"]);
      return exclusion(reason + "the operation history of a team instance.");
    case "files":
      resource("channel", "Metadata for the location where the channel's files are stored.");
      api("channel-get-filesfolder", channel + "filesFolder", ["Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All",
        "Group.Read.All", "Group.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"]);
      return exclusion(reason + "the drive folder provisioned for a channel.");
  }
}
