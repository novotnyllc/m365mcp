import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// Restrict only the named relationship. Neither the containing resource nor
// an ordinary chat or channel with the same terminal property inherits it.
type Restriction = "targetedReplies" | "preview" | "generalTags" | "personalBundle" | "goalTask";
const rules = new Map<string, { restriction: Restriction; parent: string; target?: string }>();
const routes = new Map<string, string>();
function add(restriction: Restriction, version: string, path: string, verbs: string, parent: string, target?: string) {
  for (const verb of verbs.split(" ")) {
    const key = version + " " + verb + " " + path;
    assert(!rules.has(key));
    rules.set(key, { restriction, parent, target });
    routes.set(key, [restriction, parent, target].join(" "));
  }
}

function collection(restriction: Restriction, version: string, path: string, parent: string, type: string) {
  const item = path + "/{" + type + "-id}";
  add(restriction, version, path, "GET POST", parent, type + "CollectionResponse");
  add(restriction, version, path + "/$count", "GET", type + "CollectionResponse");
  add(restriction, version, item, "GET PATCH DELETE", parent, type);
  return item;
}

for (const version of ["v1.0", "beta"]) {
  const bundles = "/drives/{drive-id}/bundles";
  const bundle = bundles + "/{driveItem-id}";
  add("personalBundle", version, bundles, "GET POST", "drive", "driveItemCollectionResponse");
  add("personalBundle", version, bundles + "/$count", "GET", "driveItemCollectionResponse");
  add("personalBundle", version, bundle, "GET", "drive", "driveItem");
  add("personalBundle", version, bundle + "/content", "GET PUT DELETE", "driveItem");
  if (version === "beta") add("personalBundle", version, bundle + "/contentStream", "GET PUT DELETE", "driveItem");
  for (const chat of ["/chats/{chat-id}", "/me/chats/{chat-id}", "/users/{user-id}/chats/{chat-id}"]) {
    add("preview", version, chat + "/lastMessagePreview", "GET PATCH DELETE", "chat", "chatMessageInfo");
    const replies = chat + "/targetedMessages/{targetedChatMessage-id}/replies";
    const reply = collection("targetedReplies", version, replies, "targetedChatMessage", "chatMessage");
    add("targetedReplies", version, replies + "/delta()", "GET", "chatMessageCollectionResponse");
    add("targetedReplies", version, replies + "/replyWithQuote", "POST", "chatMessageCollectionResponse");
    if (version === "beta") add("targetedReplies", version, replies + "/forwardToChat", "POST", "chatMessageCollectionResponse");
    for (const command of ["setReaction", "unsetReaction", "softDelete", "undoSoftDelete"]) {
      add("targetedReplies", version, reply + "/" + command, "POST", "chatMessage");
    }
    const content = collection("targetedReplies", version, reply + "/hostedContents", "chatMessage", "chatMessageHostedContent");
    add("targetedReplies", version, content + "/$value", "GET PUT DELETE", "chatMessageHostedContent");
  }
}
for (const team of ["/teams/{team-id}", "/groups/{group-id}/team",
  "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition",
  "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition"]) {
  const tag = collection("generalTags", "beta", team + "/primaryChannel/tags", "channel", "teamworkChannelTag");
  collection("generalTags", "beta", tag + "/members", "teamworkChannelTag", "teamworkTagMember");
}
// The unsupported navigation directly addresses a task. A count does not
// return task data, so leave the separate $count request for review.
add("goalTask", "beta", "/planner/goals/{plannerGoal-id}/tasks/{plannerTask-id}", "GET", "plannerGoal", "plannerTask");
verifyRoutes(routes, "655255302d7fff56ba77fbf68aa1e867613bc1dcf3382c47ac8338a50f84db4f");

export function restrictedNavigation(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  if (row.kind !== "operation" || row.documentation.length || row.scopes.length ||
      !input.models || !input.resourcePages || !input.apiRequests) return;
  const rule = rules.get(row.version + " " + row.method + " " + row.path);
  if (!rule) return;
  const topic = rule.restriction === "personalBundle" ? "Files" : rule.restriction === "goalTask" ? "Tasks" : "Teams";
  if (row.topic !== topic ||
      documented.has(requestKey(row.version, row.method + " " + row.path))) return;
  const model = input.models.get(row.id);
  assert(model?.parent === "microsoft.graph." + rule.parent &&
    model.target === (rule.target && "microsoft.graph." + rule.target), "review navigation models " + row.id);
  const { resource, api, deniedApi, exclusion } = platformEvidence(input, row);
  switch (rule.restriction) {
    case "goalTask":
      if (row.id !== "beta:planner.goals.GetTasks") return;
      resource("plannergoal", "The tasks associated with the goal. This relationship doesn't support direct retrieval or `$expand`.",
        "To identify the goals associated with a task, read the **goalIds** property of the [plannerTask]");
      resource("plannertask", "|goalIds|String collection|Read-only. The IDs of the goals associated with the task.");
      api("plannergoal-get", "GET /planner/goals/{}", ["Tasks.Read", "Tasks.ReadWrite"]);
      api("plannertask-get", "GET /planner/tasks/{}", ["Group.Read.All", "Group.ReadWrite.All", "Tasks.Read", "Tasks.ReadWrite"]);
      return exclusion("Planner prohibits direct retrieval through goal.tasks. Task goal IDs are a separate property of the task.");
    case "personalBundle":
      resource("drive", "Collection of [bundles][bundle] (albums and multi-select-shared sets of items). Only in personal OneDrive.");
      resource("bundle", "The `bundles` collection on a [drive][] is of type [driveItem][], not `bundle`.");
      deniedApi("bundle-list", "GET /drive/bundles");
      deniedApi("bundle-get", "GET /drive/bundles/{}");
      deniedApi("drive-post-bundles", "POST /drive/bundles");
      return exclusion("The bundles relationship exists only on personal OneDrive. Bundle list, get and create deny delegated work accounts.");
    case "targetedReplies":
      resource("chat", "| targetedMessages | [targetedChatMessage](targetedchatmessage.md) collection");
      resource("targetedchatmessage", "|replies|[chatMessage](../resources/chatmessage.md) collection|" +
        "Replies to the message. Currently not supported for targeted messages.");
      api("chat-delete-targetedmessages", "DELETE /users/{}/chats/{}/targetedMessages/{}", ["TeamworkTargetedMessage.ReadWrite"]);
      return exclusion("Targeted messages explicitly do not support replies. This path requires their replies relationship.");
    case "preview":
      resource("chat", "| lastMessagePreview | [chatMessageInfo](chatmessageinfo.md)",
        "Currently, only the [list chats](../api/chat-list.md) operation supports this property.");
      resource("chatmessageinfo", "This object can only be fetched as part of a list of [chats]");
      api("chat-list", "GET /chats", ["Chat.Read", "Chat.ReadBasic", "Chat.ReadWrite"]);
      return exclusion("Only List chats supports lastMessagePreview. It cannot be addressed as a separate chat resource.");
    case "generalTags":
      resource("team", "|[primaryChannel](../api/team-get-primarychannel.md)|[channel](channel.md)| The general channel for the team.");
      resource("teamworkchanneltag", "The **General** channel doesn't have a separate channel tag collection with its own tags.");
      api("team-get-primarychannel", "GET /teams/{}/primaryChannel",
        ["Channel.ReadBasic.All", "ChannelSettings.Read.All", "ChannelSettings.ReadWrite.All"]);
      api("teamworktag-list", "GET /teams/{}/tags", ["TeamworkTag.Read", "TeamworkTag.ReadWrite"]);
      return exclusion("The General channel has no channel-owned tags or tag members. Its tags belong to the team.");
  }
}

export function requestKey(version: string, request: string) {
  return version + " " + request.replace(/\{[\w-]+\}/g, "{}").toLowerCase();
}

export function documentedRequests(input: Evidence) {
  const requests = new Set<string>();
  for (const [page, entries] of input.apiRequests ?? []) {
    const version = page.slice(0, page.indexOf(":"));
    for (const request of entries) requests.add(requestKey(version, request));
  }
  return requests;
}
