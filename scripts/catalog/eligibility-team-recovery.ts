import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

type Rule = {
  type: "deletedTeam" | "deletedChat" | "chat" | "channel";
  parent: string;
  target?: string;
  slug?: string;
  request?: string;
};
const rules = new Map<string, Rule>();
const recovery = new Map<string, string>();
const exports = new Map<string, string>();
export const recoveryTasks = new Map<string, string[]>();

for (const version of ["v1.0", "beta"]) {
  function add(table: Map<string, string>, method: string, path: string, operation: string, rule: Rule, task: string) {
    const id = version + ":" + operation;
    const key = version + " " + method + " " + path;
    assert(!table.has(key) && !rules.has(id));
    table.set(key, id);
    rules.set(id, rule);
    recoveryTasks.set(id, [version + ":" + task]);
  }
  for (const [type, name, keep] of [
    ["deletedTeam", "DeletedTeams", "teams.team.GetTeam"], ["deletedChat", "DeletedChats", "chats.chat.GetChat"],
  ] as const) {
    const root = "/teamwork/" + type + "s";
    const item = root + "/{" + type + "-id}";
    const one = { type, parent: "teamwork", target: type };
    const many = { type, parent: "teamwork", target: type + "CollectionResponse" };
    add(recovery, "POST", root, "teamwork.Create" + name, many, keep);
    add(recovery, "PATCH", item, "teamwork.Update" + name, one, keep);
    add(recovery, "DELETE", item, "teamwork.Delete" + name, one, keep);
    if (type === "deletedChat") {
      add(recovery, "GET", root, "teamwork.ListDeletedChats", many, keep);
      add(recovery, "GET", item, "teamwork.GetDeletedChats", { ...one, slug: "deletedchat-get" }, keep);
      add(recovery, "GET", root + "/$count", "teamwork.deletedChats.GetCount-fc09", { type, parent: many.target }, keep);
    }
  }

  // Only functions whose own versioned OpenAPI links identify the same
  // export method listed on the bound chat or channel resource.
  for (const action of ["getAllMessages", "getAllRetainedMessages"]) {
    const chat = (action === "getAllMessages" ? "chats-" : "chat-") + action.toLowerCase();
    for (const [root, owner] of [["/chats", "chats"], ["/me/chats", "me.chats"]] as const) {
      add(exports, "GET", root + "/" + action + "()", owner + "." + action, {
        type: "chat", parent: "chatCollectionResponse", slug: chat, request: "GET /users/{}/chats/" + action,
      }, "chats.ListMessages");
    }
    function channel(root: string, owner: string) {
      add(exports, "GET", root + "/channels/" + action + "()", owner + ".channels." + action, {
        type: "channel", parent: "channelCollectionResponse", slug: "channel-" + action.toLowerCase(),
        request: "GET /teams/{}/channels/" + action,
      }, "teams.channels.ListMessages");
    }
    channel("/groups/{group-id}/team", "groups.group.team");
    if (action === "getAllRetainedMessages") channel("/teamwork/deletedTeams/{deletedTeam-id}", "teamwork.deletedTeams.deletedTeam");
    if (version === "v1.0") {
      channel("/me/joinedTeams/{team-id}", "me.joinedTeams.team");
      channel("/users/{user-id}/joinedTeams/{team-id}", "users.user.joinedTeams.team");
    }
  }
}
verifyRoutes(recovery, "2f0a0d4b92db37c497363d398198d07fd3a249970835ea5091ef54588fc0e30c");
verifyRoutes(exports, "0662b2eebd828d5958a8f6bf9ed2bf0354cb4f9c0396b77b04c5e1ded8e29fd7");

export function teamRecovery(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule) return;
  const key = row.version + " " + row.method + " " + row.path;
  assert(row.kind === "operation" && row.topic === "Teams" && (recovery.get(key) ?? exports.get(key)) === row.id,
    "review Teams recovery or export route " + row.id);
  const view = row.version === "beta" ? "beta" : "1.0";
  const url = rule.slug && "https://learn.microsoft.com/graph/api/" + rule.slug + "?view=graph-rest-" + view;
  assert.equal(input.operationEvidence?.get(row.id)?.url, url, "review Teams operation link " + row.id);
  const model = input.models?.get(row.id);
  assert(model?.parent === "microsoft.graph." + rule.parent && model.target === (rule.target && "microsoft.graph." + rule.target),
    "review Teams recovery or export model " + row.id);
  const scopes = ["Chat.ManageDeletion.All"];
  if (rule.slug === "deletedchat-get") {
    assert.deepEqual(row.documentation, [rule.slug]);
    assert.deepEqual(row.scopes, scopes);
  } else {
    assert(!row.documentation.length && !row.scopes.length &&
      !documented.has(requestKey(row.version, row.method + " " + row.path)), "review Teams reference " + row.id);
  }
  const { resource, methods, api, deniedApi, exclusion } = platformEvidence(input, row);
  if (rule.type === "chat" || rule.type === "channel") {
    assert(rule.slug && rule.request);
    resource(rule.type, "(../api/" + rule.slug + ".md)");
    deniedApi(rule.slug, rule.request);
    return exclusion("The " + rule.type + " collection function links directly to the " + rule.slug +
      " export API, which explicitly denies delegated work-account access. Individual conversation reads remain separate.");
  }

  // Keep deleted-team channels separate. They can include channels shared
  // from a different team and can still represent meaningful user content.
  const chat = rule.type === "deletedChat";
  const slug = rule.type.toLowerCase();
  const page = input.resourcePages?.get(row.version + ":resources/" + slug + ".md");
  const fields = page?.split("## Properties")[1]?.split("## Relationships")[0]?.trim().split("\n").slice(2);
  assert.deepEqual(fields, ["|id|String|The ID of a deleted " + (chat ? "chat" : "team") +
    ". Inherited from [entity](../resources/entity.md).|"], "review deleted record fields " + row.id);
  resource("entity", "The unique identifier for an entity. Read-only.");
  resource("teamwork", "|" + rule.type + "s|[" + rule.type + "](../resources/" + slug + ".md) collection|");
  if (row.method === "PATCH" || row.method === "POST") {
    assert(model.request === "microsoft.graph." + rule.type && model.response === model.request, "review deleted record body");
  }
  if (chat) {
    resource(slug, "Represents a [chat](../resources/chat.md) that was deleted in Microsoft Teams.", "## Relationships\nNone.");
    methods(slug, "deletedchat-get", "deletedchat-undodelete");
    api("chat-delete", "DELETE /chats/{}", scopes);
    api("deletedchat-get", "GET /teamwork/deletedChats/{}", scopes);
    api("deletedchat-undodelete", "POST /teamwork/deletedChats/{}/undoDelete", scopes);
    return exclusion("This targets the organization's ID-only record of an administratively deleted chat. Its documented lifecycle " +
      "is administrator deletion and restoration. The record has no conversation content or relationships.");
  }
  resource(slug, "Every deleted team is associated with a [Microsoft 365 group]",
    "shared with this deleted team or created in this deleted team.");
  methods(slug, "deletedteam-getallmessages", "teamwork-list-deletedteams");
  api("teamwork-list-deletedteams", "GET /teamwork/deletedTeams", ["Team.ReadBasic.All"]);
  deniedApi("deletedteam-getallmessages", "GET /teamwork/deletedTeams/{}/channels/getAllMessages");
  return exclusion("This " + row.method + " changes the organization's deleted-team inventory record itself. Its only field is " +
    "the inherited read-only identifier. The documented operations list records and export messages.");
}
