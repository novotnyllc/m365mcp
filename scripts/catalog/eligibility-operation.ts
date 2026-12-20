import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

type Rule = {
  topic: string;
  parent: string;
  slug: string;
  description: string;
  request: string;
  keep: string[];
};
const rules = new Map<string, Rule & { path: string; method: string }>();
const routes = new Map<string, string>();
export const operationTasks = new Map<string, string[]>();

for (const version of ["v1.0", "beta"]) {
  function add(method: string, path: string, op: string, rule: Rule) {
    const id = version + ":" + op;
    const key = version + " " + method + " " + path;
    assert(!rules.has(id) && !routes.has(key));
    routes.set(key, id);
    rules.set(id, { ...rule, path, method });
    operationTasks.set(id, rule.keep.map(task => version + ":" + task));
  }
  function replies(path: string, owner: string, chat = false) {
    const live = chat ? "chats.messages." : "teams.channels.messages.";
    add("GET", path + "/messages/{chatMessage-id}/replies/delta()", owner + ".messages.chatMessage.replies.delta", {
      topic: "Teams", parent: "chatMessageCollectionResponse", slug: "chatmessage-delta",
      description: "To get the replies for a message, use the list message replies or the get message reply operations.",
      request: "GET /users/{}/chats/getAllMessages/delta", keep: [live + "ListReplies", live + "GetReplies"],
    });
  }
  for (const [path, owner] of [["/chats/{chat-id}", "chats.chat"], ["/me/chats/{chat-id}", "me.chats.chat"],
    ["/users/{user-id}/chats/{chat-id}", "users.user.chats.chat"]] as const) replies(path, owner, true);
  function channels(path: string, owner: string) {
    replies(path + "/channels/{channel-id}", owner + ".channels.channel");
    replies(path + "/primaryChannel", owner + ".primaryChannel");
  }
  channels("/teams/{team-id}", "teams.team");
  channels("/groups/{group-id}/team", "groups.group.team");
  replies("/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}", "teamwork.deletedTeams.deletedTeam.channels.channel");
  if (version === "v1.0") {
    channels("/me/joinedTeams/{team-id}", "me.joinedTeams.team");
    channels("/users/{user-id}/joinedTeams/{team-id}", "users.user.joinedTeams.team");
  }

  add("GET", "/groups/{group-id}/sites/getAllSites()", "groups.group.sites.getAllSites", {
    topic: "SharePoint", parent: "siteCollectionResponse", slug: "site-getallsites",
    description: "List sites across geographies in an organization.", request: "GET /sites/getAllSites",
    keep: ["groups.GetSites", "sites.site.GetSite"],
  });
  for (const action of ["getAllTargetedMessages", "getAllRetainedTargetedMessages"]) {
    const retained = action.includes("Retained") ? "retained " : "";
    add("GET", "/me/teamwork/" + action + "()", "me.teamwork." + action, {
      topic: "Teams", parent: "userTeamwork", slug: "userteamwork-" + action.toLowerCase(),
      description: "Get all " + retained + "targeted messages sent to a specific user in group chats and channels.",
      request: "GET /users/{}/teamwork/" + action, keep: ["chats.ListMessages", "teams.channels.ListMessages"],
    });
  }
  if (version === "beta") {
    for (const [path, owner] of [["/bookingBusinesses", "bookingBusinesses"], ["/solutions/bookingBusinesses", "solutions.bookingBusinesses"]] as const) {
      add("POST", path + "/{bookingBusiness-id}/getStaffAvailability", owner + ".bookingBusiness.getStaffAvailability", {
        topic: "Cross-workload review", parent: "bookingBusiness", slug: "bookingbusiness-getstaffavailability",
        description: "Get the availability information of staff members of a Microsoft Bookings calendar.",
        request: "POST /solutions/bookingbusinesses/{}/getStaffAvailability", keep: [owner + ".ListAppointments"],
      });
    }
  }
}
verifyRoutes(routes, "a331d39bfc382819a48dce3dfbeaed5c09a1bd1bd381f21f0349c872ec064aff");

function field(object: unknown, key: string): unknown {
  if (object && typeof object === "object" && Object.hasOwn(object, key)) return Reflect.get(object, key);
}

// Check the description on each exact OpenAPI operation. A misleading path
// prefix or a common resource type cannot establish the scope of a function.
export function assertOperationDescriptions(version: string, paths: Record<string, unknown>, pages: ReadonlyMap<string, string>) {
  const instructions = "To get the replies for a message, use the [list message replies](chatmessage-list-replies.md) " +
    "or the [get message reply](chatmessage-get.md) operations.";
  assert(pages.get("chatmessage-delta")?.includes(instructions), "review message delta guidance");
  assert(pages.get("site-getallsites")?.includes("across geographies in an organization."), "review inventory scope");
  for (const [id, rule] of rules) {
    if (!id.startsWith(version + ":")) continue;
    const op = field(paths[rule.path], rule.method.toLowerCase());
    const description = field(op, "description");
    assert(version + ":" + String(field(op, "operationId")) === id &&
      typeof description === "string" && description.includes(rule.description), "review operation description " + id);
    if (rule.slug === "chatmessage-delta") {
      assert(description.includes("Get the list of messages from all chats in which a user is a participant"),
        "review chat delta scope " + id);
    }
  }
}

export function operationConflict(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule) return;
  assert(row.kind === "operation" && row.topic === rule.topic &&
    routes.get(row.version + " " + row.method + " " + row.path) === row.id, "review operation selector " + row.id);
  const view = row.version === "beta" ? "beta" : "1.0";
  assert.equal(input.operationEvidence?.get(row.id)?.url, "https://learn.microsoft.com/graph/api/" + rule.slug + "?view=graph-rest-" + view,
    "review operation URL " + row.id);
  assert.equal(input.models?.get(row.id)?.parent, "microsoft.graph." + rule.parent, "review operation binding " + row.id);
  // The canonical Bookings page lowercases bookingBusinesses in its HTTP
  // template. Its work-account denial must be explicit in either case.
  const key = requestKey(row.version, row.method + " " + row.path);
  assert(!row.scopes.length && !row.documentation.length, "review operation request " + row.id);
  if (documented.has(key)) {
    assert(rule.slug === "bookingbusiness-getstaffavailability" && key === requestKey(row.version, rule.request),
      "review operation request " + row.id);
    for (const [page, requests] of input.apiRequests ?? []) {
      if (!page.startsWith(row.version + ":") || page === row.version + ":api/" + rule.slug + ".md") continue;
      for (const request of requests) assert.notEqual(requestKey(row.version, request), key, "review contradictory staff page");
    }
  }
  const { api, deniedApi, resource, exclusion } = platformEvidence(input, row);
  deniedApi(rule.slug, rule.request);
  if (rule.slug === "site-getallsites") {
    resource("site", "[List sites across geographies]: ../api/site-getallsites.md");
    return exclusion("OpenAPI identifies this as organization-wide cross-geography site inventory even under a group. " +
      "The linked operation denies work-account delegation. Group site access remains separate.");
  }
  if (rule.slug === "bookingbusiness-getstaffavailability") {
    resource("bookingbusiness", "(../api/bookingbusiness-getstaffavailability.md)");
    return exclusion("This is the Bookings staff availability operation. Its permission table explicitly denies delegated work accounts.");
  }
  if (rule.parent === "userTeamwork") {
    resource("userteamwork", "(../api/" + rule.slug + ".md)");
    return exclusion("The targeted-message export linked to this userTeamwork function explicitly denies delegated work accounts.");
  }
  resource("chatmessage", "(../api/chatmessage-delta.md)", "(../api/chatmessage-list-replies.md)", "(../api/chatmessage-get.md)");
  const list = "GET /teams/{}/channels/{}/messages/{}/replies";
  const scopes = ["ChannelMessage.Read.All", "Chat.Read", "Chat.ReadWrite", "Group.Read.All", "Group.ReadWrite.All"];
  api("chatmessage-list-replies", list, row.version === "beta" ? scopes : ["ChannelMessage.Read.All", "Group.Read.All", "Group.ReadWrite.All"]);
  api("chatmessage-get", list + "/{}", scopes);
  return exclusion("The linked delta operation tracks messages across a user's chats. Its reference and this OpenAPI operation " +
    "explicitly direct reply retrieval to list or get replies. A delta on a single message's replies conflicts with that instruction.");
}
