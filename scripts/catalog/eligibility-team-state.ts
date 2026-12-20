import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// A template can contain initial content, app configuration, private channel
// definitions and membership settings. The cases below need operational state
// belonging to a provisioned team. Never match by terminal property alone.
type Proof = ReturnType<typeof platformEvidence>;
type Rule = {
  parent: string;
  target?: string;
  link?: string;
  verify: (proof: Proof) => string;
};
const routes = new Map<string, string>();
const rules = new Map<string, Rule>();
export const teamStateTasks = new Map<string, string[]>();
const team = "/teams/{}";
const channel = team + "/channels/{}";
const memberRead = ["ChannelMember.Read.All", "ChannelMember.ReadWrite.All"];
const tagRead = ["TeamworkTag.Read", "TeamworkTag.ReadWrite"];
const scheduleRead = ["Group.Read.All", "Group.ReadWrite.All", "Schedule.Read.All", "Schedule.ReadWrite.All"];

for (const [index, root, prefix, actions] of [
  [0, "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition",
    "teamTemplateDefinition", "teamTemplateDefinition.teamTemplateDefinition"],
  [1, "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition",
    "teamwork.teamTemplates.definitions", "teamwork.teamTemplates.teamTemplate.definitions.teamTemplateDefinition"],
] as const) {
  function add(method: string, suffix: string, operation: string, keep: string, rule: Rule) {
    const id = "beta:" + (rule.link ? actions : prefix) + ".teamDefinition." + operation;
    const key = "beta " + method + " " + root + suffix;
    assert(!routes.has(key) && !rules.has(id));
    routes.set(key, id);
    rules.set(id, rule);
    teamStateTasks.set(id, ["beta:teamwork.teamTemplates.definitions.GetTeamDefinition", "beta:teams.team.CreateTeam", "beta:teams." + keep]);
  }

  function collection(path: string, owner: string, parent: string, label: string, type: string,
    hashes: [string, string], keep: string, verify: Rule["verify"], create = true) {
    const property = label.charAt(0).toLowerCase() + label.slice(1);
    const list = path + "/" + property;
    const item = list + "/{" + type + "-id}";
    const one = { parent, target: type, verify };
    const many = { parent, target: type + "CollectionResponse", verify };
    add("GET", list, owner + "List" + label, keep, many);
    if (create) add("POST", list, owner + "Create" + label, keep, many);
    add("GET", list + "/$count", owner + property + ".GetCount-" + hashes[index], keep, { parent: many.target, verify });
    add("GET", item, owner + "Get" + label, keep, one);
    add("PATCH", item, owner + "Update" + label, keep, one);
    add("DELETE", item, owner + "Delete" + label, keep, one);
    return item;
  }

  add("GET", "/group", "GetGroup", "GetGroup", {
    parent: "team", target: "group",
    verify({ api }) {
      api("team-get", "GET " + team, ["Directory.Read.All", "Directory.ReadWrite.All", "Group.Read.All",
        "Group.ReadWrite.All", "Team.ReadBasic.All", "TeamSettings.Read.All", "TeamSettings.ReadWrite.All"]);
      return "the backing Microsoft 365 group with the same identifier as a created team";
    },
  });

  function tags(inChannel: boolean): Rule["verify"] {
    return ({ resource, api }) => {
      resource("teamworktagmember", "Represents a user in a team who has a tag applied to them.", "The user ID of the member.");
      if (inChannel) {
        resource("teamworkchanneltag", "Use the team that hosts the channel when managing channel tags, including for shared channels.",
          "The identifier of the team that hosts the owning channel.");
        api("channel-list-tags", "GET " + channel + "/tags", tagRead);
        api("channel-post-tags", "POST " + channel + "/tags", ["TeamworkTag.ReadWrite"]);
        api("teamworkchanneltag-list-members", "GET " + channel + "/tags/{}/members", tagRead);
        return "a host channel's tag and the channel members assigned to it";
      }
      resource("teamworktag", "ID of the team in which the tag is defined.", "Users assigned to the tag.");
      api("teamworktag-list", "GET " + team + "/tags", tagRead);
      api("teamworktag-post", "POST " + team + "/tags", ["TeamworkTag.ReadWrite"]);
      api("teamworktagmember-list", "GET " + team + "/tags/{}/members", tagRead);
      return "tags defined for the members of a particular team";
    };
  }
  const tag = collection("", "", "team", "Tags", "teamworkTag", ["cbc1", "7f73"], "ListTags", tags(false));
  collection(tag, "tags.", "teamworkTag", "Members", "teamworkTagMember", ["7402", "9a58"], "tags.ListMembers", tags(false));
  const channelTag = collection("/channels/{channel-id}", "channels.", "channel", "Tags", "teamworkChannelTag",
    ["a7ac", "9717"], "channels.ListTags", tags(true));
  // The member POST already has a separate application-only proof.
  collection(channelTag, "channels.tags.", "teamworkChannelTag", "Members", "teamworkTagMember",
    ["913b", "15fb"], "channels.tags.ListMembers", tags(true), false);

  collection("/schedule", "schedule.", "schedule", "Shifts", "shift", ["ba39", "ed41"], "schedule.ListShifts", ({ resource, api }) => {
    resource("schedule", "The shifts in the schedule.");
    resource("shift", "ID of the user assigned to the **shift**. Required.", "ID of the scheduling group the **shift** is part of. Required.");
    api("schedule-list-shifts", "GET " + team + "/schedule/shifts", scheduleRead);
    return "scheduled work assigned to a user in a scheduling group";
  });
  collection("/schedule", "schedule.", "schedule", "TimesOff", "timeOff", ["7712", "dfcb"], "schedule.ListTimesOff", ({ resource, api }) => {
    resource("schedule", "The instances of times off in the schedule.");
    resource("timeoff", "ID of the user assigned to the **timeOff**. Required.");
    api("schedule-list-timesoff", "GET " + team + "/schedule/timesOff", scheduleRead);
    return "a user's assigned time off";
  });

  function action(path: string, op: string, parent: string, link: string, keep: string, request: string,
    scopes: string[], reason: string) {
    const method = request.split(" ")[0];
    assert(method === "GET" || method === "POST");
    add(method, path, op, "team." + keep, { parent, link, verify({ api }) {
      api(link, request, scopes);
      return reason;
    } });
  }
  action("/schedule/share", "schedule.share", "schedule", "schedule-share", "schedule.share", "POST " + team + "/schedule/share",
    ["Group.ReadWrite.All", "Schedule.ReadWrite.All"], "publishing assigned shifts and time off to schedule members");
  action("/clone", "clone", "team", "team-clone", "clone", "POST " + team + "/clone",
    ["Directory.ReadWrite.All", "Group.ReadWrite.All", "Team.Create"], "cloning an existing team and its corresponding group");
  action("/sendActivityNotification", "sendActivityNotification", "team", "team-sendactivitynotification", "sendActivityNotification",
    "POST " + team + "/sendActivityNotification", ["TeamsActivity.Send"], "delivery to a team's activity feed");

  function bulk(path: string, owner: string) {
    for (const name of ["add", "remove"]) {
      const link = name === "add" ? "conversationmembers-add" : "conversationmember-remove";
      const permissions = name === "add" ? ["TeamMember.ReadWrite.All", "TeamMember.ReadWriteNonOwnerRole.All"] : ["TeamMember.ReadWrite.All"];
      action(path + "/" + name, owner + "." + name, "conversationMemberCollectionResponse", link, "members." + name,
        "POST " + team + "/members/" + name, permissions, "the linked bulk " + name + " action on an existing team's membership");
    }
  }
  bulk("/members", "members");
  for (const name of ["archive", "unarchive"]) {
    action("/" + name, name, "team", "team-" + name, name, "POST " + team + "/" + name,
      ["Directory.ReadWrite.All", "Group.ReadWrite.All", "TeamSettings.ReadWrite.All"], "changing a team's archived state");
  }
  for (const [path, owner, op] of [
    ["/channels/{channel-id}", "channels.", "channels.channel."], ["/primaryChannel", "primaryChannel.", "primaryChannel."],
  ] as const) {
    collection(path, owner, "channel", "AllMembers", "conversationMember", owner === "channels." ? ["8b96", "b942"] : ["0150", "1c0c"],
      "channels.ListAllMembers", ({ resource, api }) => {
        resource("channel", "It includes both direct and indirect members of shared channels.");
        api("channel-list-allmembers", "GET " + channel + "/allMembers", memberRead);
        return "the aggregate of direct and inherited channel memberships from actual teams";
      });
    for (const field of ["members", "allMembers", "joinedUsers"]) bulk(path + "/" + field, op + field);
    for (const name of ["archive", "unarchive", "provisionEmail", "removeEmail"]) {
      action(path + "/" + name, op + name, "channel", "channel-" + name.toLowerCase(), "channels.channel." + name,
        "POST " + channel + "/" + name, ["ChannelSettings.ReadWrite.All"],
        name.endsWith("Email") ? "managing a channel's provisioned email address" : "changing a channel's archived state");
    }
    const access = "/doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')";
    action(path + access, op + "doesUserHaveAccess", "channel", "channel-doesuserhaveaccess", "channels.channel.doesUserHaveAccess",
      "GET " + channel + access, memberRead, "checking whether a particular user has access to the channel");
  }
  for (const command of ["getAllMessages", "getAllRetainedMessages"]) {
    const link = "channel-" + command.toLowerCase();
    add("GET", "/channels/" + command + "()", "channels." + command, "channels.ListMessages", {
      parent: "channelCollectionResponse", link, verify({ deniedApi }) {
        deniedApi(link, "GET " + team + "/channels/" + command);
        return "multi-channel message export, whose linked operation also denies work-account delegation";
      },
    });
  }
}
verifyRoutes(routes, "0d19bd72d70cd42c2ea83abe8e12e8688081f006df0574396f3d67814272afe5");

export function teamState(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule) return;
  assert(row.kind === "operation" && row.topic === "Teams" && routes.get(row.version + " " + row.method + " " + row.path) === row.id,
    "review template state route " + row.id);
  const url = rule.link && "https://learn.microsoft.com/graph/api/" + rule.link + "?view=graph-rest-beta";
  assert(!row.scopes.length && !row.documentation.length && input.operationEvidence?.get(row.id)?.url === url &&
    !documented.has(requestKey(row.version, row.method + " " + row.path)), "review template state references " + row.id);
  const model = input.models?.get(row.id);
  assert(model?.parent === "microsoft.graph." + rule.parent && model.target === (rule.target && "microsoft.graph." + rule.target),
    "review template state model " + row.id);
  if (rule.target) {
    const item = "microsoft.graph." + rule.target.replace(/CollectionResponse$/, "");
    if (row.method === "POST" || row.method === "PATCH") {
      assert(model.request === item && model.response === item, "review template write schema " + row.id);
    }
    if (row.method === "GET") {
      assert(model.response === model.target && (!rule.target.endsWith("CollectionResponse") || model.collection === item),
        "review template read schema " + row.id);
    }
  }
  const proof = platformEvidence(input, row);
  proof.resource("teamtemplatedefinition", "Generic representation of a team template definition",
    "Encoded64 of `templateId` + `audience` + `locale`", "|teamDefinition|[team](../resources/team.md)|");
  proof.resource("teamstemplate", "even content that should be provisioned in a new team created using the template");
  proof.resource("team", "Every team is associated with a [Microsoft 365 group]", "The group has the same ID as the team");
  proof.api("teamtemplatedefinition-get-teamdefinition", "GET /teamwork/teamTemplates/{}/definitions/{}/teamDefinition", ["TeamTemplates.Read"]);
  return proof.exclusion("A generic definition selects a template, audience and locale. It selects no provisioned team for " +
    rule.verify(proof) + ".");
}
