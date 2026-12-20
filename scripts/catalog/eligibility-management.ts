import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// These restrictions are in the API prose. Permission breadth alone does
// not distinguish a hub publication from a site-local content type copy.
export function assertManagementPages(version: string, pages: ReadonlyMap<string, string>) {
  function requireText(slug: string, statement: string) {
    assert(pages.get(slug)?.includes(statement), "review management restriction " + version + ":" + slug);
  }
  requireText("contenttype-publish", "present in " + (version === "beta" ? "a" : "the") + " content type hub site.");
  requireText("contenttype-unpublish", "Unpublish a [contentType][] from a content type hub site.");
  requireText("contenttype-associatewithhubsites", "enforced on existing lists in the hub sites");
  requireText("chat-delete", "this operation only works for tenant admins and Teams service admins.");
  requireText("deletedchat-undodelete", version === "beta" ? "This operation isn't supported for non-admin users."
    : "This operation is not supported for non-admin users.");
  for (const slug of ["chats-getallmessages", "chat-getallretainedmessages", "channel-getallmessages", "channel-getallretainedmessages"]) {
    requireText(slug, "[Export content with the Microsoft Teams export APIs]");
  }
  for (const feed of ["used", "shared"]) {
    requireText("insights-list-" + feed, "The `/insights/" + feed + "` API is deprecated and will stop returning data after November 2026.");
  }
  if (version === "beta") {
    requireText("channel-post-tags", "Required. Between 1 and 25 initial members. Each member requires a **userId**");
    requireText("teamworktag-post", "The unique identifier for the members of the team to add to the tag.");
    requireText("channel-list-allmembers", "Users who are members of a team with which the channel is shared");
    requireText("team-clone", "This operation also creates a copy of the corresponding [group]");
    requireText("team-sendactivitynotification", "Send an activity feed notification in the scope of a team.");
    requireText("schedule-share", "time range with schedule members.");
    requireText("conversationmembers-add", "Add multiple members in a single request to a [team]");
    requireText("conversationmember-remove", "Remove multiple members from a [team]");
    requireText("teamworkchanneltag-post-members", "This API supports application permissions only.");
    requireText("teamworkchanneltag-post-members", "To create a tag with initial members by using delegated permissions");
  }
}

type Rule = {
  topic: "SharePoint" | "Files" | "Teams";
  parent: string;
  target?: string;
  task: "publish" | "unpublish" | "associateWithHubSites" | "chat" | "tag" | "time" | "label" | "dlp" | "settings" | "results";
  keep: string;
};
const routes = new Map<string, string>();
const rules = new Map<string, Rule>();
function add(version: string, method: string, path: string, operation: string, rule: Rule) {
  const id = version + ":" + operation;
  const key = version + " " + method + " " + path;
  assert(!routes.has(key) && !rules.has(id));
  routes.set(key, id);
  rules.set(id, rule);
}

for (const version of ["v1.0", "beta"]) {
  for (const [path, prefix] of [
    ["/sites/{site-id}", "sites.site"],
    ["/groups/{group-id}/sites/{site-id}", "groups.group.sites.site"],
    ["/sites/{site-id}/lists/{list-id}", "sites.site.lists.list"],
    ["/groups/{group-id}/sites/{site-id}/lists/{list-id}", "groups.group.sites.site.lists.list"],
    ["/drives/{drive-id}/list", "drives.drive.list"],
    ["/shares/{sharedDriveItem-id}/list", "shares.sharedDriveItem.list"],
  ] as const) {
    for (const task of ["publish", "unpublish", "associateWithHubSites"] as const) {
      add(version, "POST", path + "/contentTypes/{contentType-id}/" + task, prefix + ".contentTypes.contentType." + task, {
        topic: path.includes("/sites/") ? "SharePoint" : "Files", parent: "contentType", task,
        keep: "sites.site." + (path.endsWith("/list") || path.endsWith("/{list-id}") ? "lists.list." : "") +
          "contentTypes.addCopyFromContentTypeHub",
      });
    }
  }
  for (const [path, user] of [["/me", "me"], ["/users/{user-id}", "users"]] as const) {
    add(version, "DELETE", path + "/chats/{chat-id}", user + ".DeleteChats",
      { topic: "Teams", parent: "user", target: "chat", task: "chat", keep: "chats.chat.removeAllAccessForUser" });
  }
}

for (const [owner, service] of [
  ["/sites/{site-id}", "sites"], ["/groups/{group-id}/sites/{site-id}", "groups.sites"],
] as const) {
  const path = owner + "/informationProtection/";
  const prefix = service + ".informationProtection.";
  const action = service === "sites" ? "sites.site.informationProtection." : "groups.group.sites.site.informationProtection.";
  const labels = "sensitivityLabels/{sensitivityLabel-id}/";
  const requests = "threatAssessmentRequests/{threatAssessmentRequest-id}/";
  for (const [property, name, task, parent, target, keep] of [
    ["sensitivityLabels", "SensitivityLabels", "label", "informationProtection", "sensitivityLabel", action + "sensitivityLabels.evaluate"],
    [labels + "sublabels", "Sublabels", "label", "sensitivityLabel", "sensitivityLabel",
      action + "sensitivityLabels.sensitivityLabel.sublabels.evaluate"],
    ["dataLossPreventionPolicies", "DataLossPreventionPolicies", "dlp", "informationProtection", "dataLossPreventionPolicy",
      action + "dataLossPreventionPolicies.evaluate"],
    ["sensitivityPolicySettings", "SensitivityPolicySettings", "settings", "informationProtection", "sensitivityPolicySettings",
      prefix + "GetSensitivityPolicySettings"],
    [requests + "results", "Results", "results", "threatAssessmentRequest", "threatAssessmentResult",
      prefix + "threatAssessmentRequests.ListResults"],
  ] as const) {
    for (const [method, verb] of [["POST", "Create"], ["DELETE", "Delete"], ["PATCH", "Update"]] as const) {
      if (task === "settings" && method === "POST") continue;
      const suffix = method === "POST" || task === "settings" ? "" : "/{" + target + (name === "Sublabels" ? "-id1}" : "-id}");
      const relation = name === "Sublabels" ? "sensitivityLabels." : task === "results" ? "threatAssessmentRequests." : "";
      add("beta", method, path + property + suffix, prefix + relation + verb + name,
        { topic: "SharePoint", task, parent, target, keep });
    }
  }
}

add("beta", "POST", "/groups/{group-id}/team/schedule/timeCards/{timeCard-id}/confirmForUser",
  "groups.group.team.schedule.timeCards.timeCard.confirmForUser",
  { topic: "Teams", task: "time", parent: "timeCard", keep: "groups.group.team.schedule.timeCards.timeCard.confirm" });
for (const [owner, prefix] of [
  ["/groups/{group-id}/team", "groups.team"],
  ["/teamwork/deletedTeams/{deletedTeam-id}", "teamwork.deletedTeams"],
  ["/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition", "teamTemplateDefinition.teamDefinition"],
  ["/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition",
    "teamwork.teamTemplates.definitions.teamDefinition"],
] as const) {
  add("beta", "POST", owner + "/channels/{channel-id}/tags/{teamworkChannelTag-id}/members", prefix + ".channels.tags.CreateMembers",
    { topic: "Teams", task: "tag", parent: "teamworkChannelTag", target: "teamworkTagMember", keep: "teams.channels.CreateTags" });
}
verifyRoutes(routes, "9a96bbe03602f34db67f6cdb0464f2fe3d0565401e255f1f279cd2a82ba92879");

export function management(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule || row.kind !== "operation" || row.topic !== rule.topic || !input.models || !input.resourcePages || !input.apiRequests ||
      row.id !== row.version + ":" + row.operationId || routes.get(row.version + " " + row.method + " " + row.path) !== row.id) return;
  const { task, parent, target } = rule;
  const hub = parent === "contentType";
  const slug = "contenttype-" + task.toLowerCase();
  const key = row.version + ":api/" + slug + ".md";
  const view = row.version === "beta" ? "beta" : "1.0";
  const reference = hub ? "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-" + view : undefined;
  assert.equal(input.operationEvidence?.get(row.id)?.url, reference, "review management operation link " + row.id);
  const direct = hub && row.path.startsWith("/sites/{site-id}/contentTypes/");
  if (direct) {
    assert.deepEqual(row.documentation, [slug]);
    assert.deepEqual(row.scopes, input.pageScopes.get(key));
  } else if (row.documentation.length || row.scopes.length || documented.has(requestKey(row.version, row.method + " " + row.path))) return;

  const model = input.models.get(row.id);
  assert(model?.parent === "microsoft.graph." + parent, "review management parent " + row.id);
  if (target) {
    const name = "microsoft.graph." + target;
    assert.equal(model.target, name + (row.method === "POST" ? "CollectionResponse" : ""), "review management target " + row.id);
    if (row.method !== "DELETE") assert(model.request === name && model.response === name, "review definition payload " + row.id);
  }
  const { api, resource, deniedApi, exclusion } = platformEvidence(input, row);
  switch (task) {
    case "publish": case "unpublish": case "associateWithHubSites":
      resource("contenttype", "Enforcing a content type means that the content type is applied to the lists in the enforced sites.");
      api(slug, "POST /sites/{}/contentTypes/{}/" + task,
        task === "associateWithHubSites" ? ["Sites.FullControl.All", "Sites.Manage.All"] : ["Sites.FullControl.All"]);
      return exclusion("Content type " + task + " controls hub publication or enforcement across sites. Local copies retain separate review.");
    case "chat":
      resource("chat", "(../api/chat-delete.md)");
      api("chat-delete", "DELETE /chats/{}", ["Chat.ManageDeletion.All"]);
      return exclusion("Soft-deleting the entire chat requires a tenant or Teams service administrator. Removing access for a user is separate.");
    case "time":
      resource("timecard", "(../api/timecard-confirmforuser.md)", "(../api/timecard-confirm.md)");
      deniedApi("timecard-confirmforuser", "POST /teams/{}/schedule/timeCards/{}/confirmForUser");
      api("timecard-confirm", "POST /teams/{}/schedule/timeCards/{}/confirm", ["Schedule.ReadWrite.All"]);
      return exclusion("Confirming a time card for another user explicitly denies work-account delegation. Self-confirmation stays separate.");
    case "tag":
      resource("teamworkchanneltag", "(../api/teamworkchanneltag-post-members.md)");
      deniedApi("teamworkchanneltag-post-members", "POST /teams/{}/channels/{}/tags/{}/members");
      api("channel-post-tags", "POST /teams/{}/channels/{}/tags", ["TeamworkTag.ReadWrite"]);
      return exclusion("Adding members to an existing channel tag requires an application. Delegated tag creation can include initial members.");
    case "results":
      resource("threatassessmentrequest", "A collection of threat assessment results. Read-only.");
      resource("threatassessmentresult", "The result message for each threat assessment.");
      api("threatassessmentrequest-get", "GET /informationProtection/threatAssessmentRequests/{}", ["ThreatAssessment.ReadWrite.All"]);
      return exclusion("The assessment service produces read-only results. User submissions and reading results remain separate.");
    case "settings":
      resource("security-informationprotectionpolicysetting", "whether mandatory labeling is enabled", "default label for an organization");
      return exclusion("The sensitivity policy settings control mandatory labeling and downgrade justification.");
    case "dlp":
      resource("tenantdatasecurityandgovernance", "against tenant data protection policies");
      return exclusion("Managing the named data loss prevention policy itself is policy administration. Content evaluation remains separate.");
    case "label":
      resource("tenantdatasecurityandgovernance", "applicable across the entire tenant");
      api("sensitivitylabel-get", "GET /security/dataSecurityAndGovernance/sensitivityLabels/{}",
        ["SensitivityLabel.Read", "SensitivityLabels.Read.All"]);
      return exclusion("Changing the sensitivity label or sublabel definition manages policy. Reading and applying labels remain separate.");
  }
}

export const managementTasks = new Map<string, readonly string[]>();
for (const [id, { keep }] of rules) managementTasks.set(id, [id.slice(0, id.indexOf(":") + 1) + keep]);
