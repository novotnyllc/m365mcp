import assert from "node:assert/strict";
import test from "node:test";
import { eligibility } from "./eligibility.ts";
import type { Evidence, Source } from "./families.ts";

function operation(path: string, method = "GET", version = "beta"): Extract<Source,{kind: "operation"}> {
  return { id: version + ":operation", version, kind: "operation", operationId: "operation", path, method, topic: "Teams",
    selector: "example", subgroup: "example", unusual: false, body: false, parameters: [], grouped: [], scopes: [], documentation: [] };
}
function check(source: Source, input: Omit<Evidence, "sources">) {
  const [decision] = eligibility({ ...input, sources: [source] });
  assert(decision && decision.sourceId === source.id);
  return decision;
}

for (const version of ["v1.0", "beta"]) {
  test(version + " targeted reply exclusion requires an explicitly unsupported ancestor and typed descendant", () => {
    const path = "/me/chats/{chat-id}/targetedMessages/{targetedChatMessage-id}/replies/{chatMessage-id}/hostedContents";
    const row = operation(path, "POST", version);
    const page = version + ":api/chat-delete-targetedmessages.md";
    const input = {
      models: new Map([[row.id, {parent: "microsoft.graph.chatMessage", target: "microsoft.graph.chatMessageHostedContentCollectionResponse"}]]),
      resourcePages: new Map([
        [version + ":resources/chat.md", "| targetedMessages | [targetedChatMessage](targetedchatmessage.md) collection"],
        [version + ":resources/targetedchatmessage.md", "|replies|[chatMessage](../resources/chatmessage.md) collection|" +
          "Replies to the message. Currently not supported for targeted messages."],
      ]),
      pageScopes: new Map([[page, ["TeamworkTargetedMessage.ReadWrite"]]]),
      apiRequests: new Map([[page, new Set(["DELETE /users/{}/chats/{}/targetedMessages/{}"])]]),
    };
    assert.equal(check(row, input).kind, "excluded");
    for (const candidate of [path.replace("targetedMessages/{targetedChatMessage-id}", "messages/{chatMessage-id}"),
      path.replace("/replies/{chatMessage-id}", ""), path + "/other"]) {
      assert.equal(check({ ...row, path: candidate }, input).kind, "pending");
    }
    assert.throws(() => check(row, { ...input, models: new Map() }), /navigation models/);
    assert.throws(() => check(row, { ...input, resourcePages: new Map() }), /resource evidence/);
    assert.throws(() => check(row, { ...input, pageScopes: new Map() }), /permission evidence/);
    assert.equal(check({ ...row, scopes: ["Chat.ReadWrite"] }, input).kind, "pending");
    assert.equal(check({ ...row, documentation: ["new"] }, input).kind, "pending");
    input.apiRequests.set(version + ":api/new.md", new Set(["POST /me/chats/{}/targetedMessages/{}/replies/{}/hostedContents"]));
    assert.equal(check(row, input).kind, "pending");
  });
}

test("the chat preview is limited to list chats, including against generated writes", () => {
  const row = operation("/chats/{chat-id}/lastMessagePreview");
  const page = "beta:api/chat-list.md";
  const input = {
    models: new Map([[row.id, {parent: "microsoft.graph.chat", target: "microsoft.graph.chatMessageInfo"}]]),
    pageScopes: new Map([[page, ["Chat.Read", "Chat.ReadBasic", "Chat.ReadWrite"]]]),
    apiRequests: new Map([[page, new Set(["GET /chats"])]]),
    resourcePages: new Map([
      ["beta:resources/chat.md", "| lastMessagePreview | [chatMessageInfo](chatmessageinfo.md) " +
        "Currently, only the [list chats](../api/chat-list.md) operation supports this property."],
      ["beta:resources/chatmessageinfo.md", "This object can only be fetched as part of a list of [chats]"],
    ]),
  };
  for (const method of ["GET", "PATCH", "DELETE"]) assert.equal(check({ ...row, method }, input).kind, "excluded");
  assert.equal(check(operation("/chats"), input).kind, "pending");
  input.resourcePages.delete("beta:resources/chatmessageinfo.md");
  assert.throws(() => check(row, input), /resource evidence/);
});

test("General lacks channel-owned tags while team and explicitly addressed channel tags remain open", () => {
  const row = operation("/teams/{team-id}/primaryChannel/tags");
  const primary = "beta:api/team-get-primarychannel.md";
  const tags = "beta:api/teamworktag-list.md";
  const input = {
    models: new Map([[row.id, {parent: "microsoft.graph.channel", target: "microsoft.graph.teamworkChannelTagCollectionResponse"}]]),
    pageScopes: new Map([[primary, ["Channel.ReadBasic.All", "ChannelSettings.Read.All", "ChannelSettings.ReadWrite.All"]],
      [tags, ["TeamworkTag.Read", "TeamworkTag.ReadWrite"]]]),
    apiRequests: new Map([[primary, new Set(["GET /teams/{}/primaryChannel"])], [tags, new Set(["GET /teams/{}/tags"])]]),
    resourcePages: new Map([
      ["beta:resources/team.md", "|[primaryChannel](../api/team-get-primarychannel.md)|[channel](channel.md)| The general channel for the team."],
      ["beta:resources/teamworkchanneltag.md", "The **General** channel doesn't have a separate channel tag collection with its own tags."],
    ]),
  };
  assert.equal(check(row, input).kind, "excluded");
  for (const path of ["/teams/{team-id}/tags", "/teams/{team-id}/channels/{channel-id}/tags"]) {
    assert.equal(check(operation(path), input).kind, "pending");
  }
  input.resourcePages.delete("beta:resources/team.md");
  assert.throws(() => check(row, input), /resource evidence/);
});

test("personal OneDrive bundles require the drive restriction and three explicit delegated denials", () => {
  const row = { ...operation("/drives/{drive-id}/bundles/{driveItem-id}/content", "PUT"), topic: "Files" };
  const list = "beta:api/bundle-list.md";
  const get = "beta:api/bundle-get.md";
  const create = "beta:api/drive-post-bundles.md";
  const input = {
    models: new Map([[row.id, {parent: "microsoft.graph.driveItem"}]]),
    pageScopes: new Map([[list, []], [get, []], [create, []]]),
    unsupported: new Set([list, get, create]),
    apiRequests: new Map([[list, new Set(["GET /drive/bundles"])], [get, new Set(["GET /drive/bundles/{}"])],
      [create, new Set(["POST /drive/bundles"])]]),
    resourcePages: new Map([
      ["beta:resources/drive.md", "Collection of [bundles][bundle] (albums and multi-select-shared sets of items). Only in personal OneDrive."],
      ["beta:resources/bundle.md", "The `bundles` collection on a [drive][] is of type [driveItem][], not `bundle`."],
    ]),
  };
  assert.equal(check(row, input).kind, "excluded");
  assert.equal(check({ ...row, path: row.path.replace("/bundles/", "/items/") }, input).kind, "pending");
  assert.equal(check({ ...row, method: "POST", path: "/drive/bundles/{}/archive" }, input).kind, "pending");
  assert.equal(check({ ...row, scopes: ["Files.ReadWrite"] }, input).kind, "pending");
  for (const page of input.unsupported) {
    const supported = new Set(input.unsupported);
    supported.delete(page);
    assert.throws(() => check(row, { ...input, unsupported: supported }), /work-account denial/);
  }
  input.resourcePages.delete("beta:resources/drive.md");
  assert.throws(() => check(row, input), /resource evidence/);
});

test("goal.tasks forbids direct task retrieval without deciding the count or ordinary goal and task reads", () => {
  const row = { ...operation("/planner/goals/{plannerGoal-id}/tasks/{plannerTask-id}"),
    id: "beta:planner.goals.GetTasks", operationId: "planner.goals.GetTasks", topic: "Tasks" };
  const goal = "beta:api/plannergoal-get.md";
  const task = "beta:api/plannertask-get.md";
  const input = {
    models: new Map([[row.id, {parent: "microsoft.graph.plannerGoal", target: "microsoft.graph.plannerTask"}]]),
    pageScopes: new Map([[goal, ["Tasks.Read", "Tasks.ReadWrite"]], [task, ["Group.Read.All", "Group.ReadWrite.All", "Tasks.Read", "Tasks.ReadWrite"]]]),
    apiRequests: new Map([[goal, new Set(["GET /planner/goals/{}"])], [task, new Set(["GET /planner/tasks/{}"])]]),
    resourcePages: new Map([
      ["beta:resources/plannergoal.md", "The tasks associated with the goal. This relationship doesn't support direct retrieval or `$expand`. " +
        "To identify the goals associated with a task, read the **goalIds** property of the [plannerTask]"],
      ["beta:resources/plannertask.md", "|goalIds|String collection|Read-only. The IDs of the goals associated with the task."],
    ]),
  };
  assert.equal(check(row, input).kind, "excluded");
  for (const path of ["/planner/goals/{plannerGoal-id}", "/planner/goals/{plannerGoal-id}/tasks/$count", "/planner/tasks/{plannerTask-id}"]) {
    assert.equal(check({ ...row, path }, input).kind, "pending");
  }
  input.resourcePages.delete("beta:resources/plannergoal.md");
  assert.throws(() => check(row, input), /resource evidence/);
});
