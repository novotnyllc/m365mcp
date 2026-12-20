import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

type Rule = {
  task: "owner" | "quota" | "policy" | "governance";
  parent?: string;
  target?: string;
  action?: "startWorkingTime" | "endWorkingTime";
};
const rules = new Map<string, Rule>();
const routes = new Map<string, string>();
export const accountTasks = new Map<string, string[]>();

for (const version of ["v1.0", "beta"]) {
  function add(method: string, path: string, operation: string, rule: Rule, keep: string[]) {
    const key = version + " " + method + " " + path;
    const id = version + ":" + operation;
    assert(!rules.has(id) && !routes.has(key));
    routes.set(key, id);
    rules.set(id, rule);
    accountTasks.set(id, keep.map(task => version + ":" + task));
  }
  for (const [type, cast, count] of [["group", "Group", "a694"], ["orgContact", "OrgContact", "b70b"]] as const) {
    const path = "/groups/{group-id}/owners/";
    const list = path + "graph." + type;
    const collection = type + "CollectionResponse";
    const keep = ["groups.ListOwners"];
    add("GET", path + "{directoryObject-id}/graph." + type, "groups.GetOwners.As" + cast,
      { task: "owner", target: type }, keep);
    add("GET", list, "groups.ListOwners.As" + cast,
      { task: "owner", parent: "directoryObjectCollectionResponse", target: collection }, keep);
    add("GET", list + "/$count", "groups.Owners.GetCount.As" + cast + "-" + count,
      { task: "owner", parent: collection }, keep);
  }
  for (const [path, owner, user] of [["/me", "me", "me"], ["/users/{user-id}", "users", "users.user"]] as const) {
    const root = path + "/solutions";
    const keep = [owner + ".GetSolutions", owner + ".solutions.GetWorkingTimeSchedule"];
    for (const [method, verb] of [["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
      add(method, root, owner + "." + verb + "Solutions",
        { task: "policy", parent: "user", target: "userSolutionRoot" }, keep);
      add(method, root + "/workingTimeSchedule", owner + ".solutions." + verb + "WorkingTimeSchedule",
        { task: "policy", parent: "userSolutionRoot", target: "workingTimeSchedule" }, keep);
      const actions = user + ".dataSecurityAndGovernance.";
      add(method, path + "/dataSecurityAndGovernance", owner + "." + verb + "DataSecurityAndGovernance",
        { task: "governance", parent: "user", target: "userDataSecurityAndGovernance" },
        [actions + "processContent", actions + "protectionScopes.compute"]);
    }
    if (owner === "me") {
      for (const action of ["startWorkingTime", "endWorkingTime"] as const) {
        add("POST", root + "/workingTimeSchedule/" + action, "me.solutions.workingTimeSchedule." + action,
          { task: "policy", parent: "workingTimeSchedule", action }, keep);
      }
    }
  }
  if (version === "beta") {
    for (const [root, prefix] of [
      ["/me/settings/storage", "me.settings.storage"], ["/users/{user-id}/settings/storage", "users.settings.storage"],
      ["/storage/settings", "storage.settings"],
    ] as const) {
      const type = "serviceStorageQuotaBreakdown";
      const path = root + "/quota/services";
      for (const [method, verb] of [["POST", "Create"], ["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
        add(method, path + (method === "POST" ? "" : "/{" + type + "-id}"), prefix + ".quota." + verb + "Services",
          { task: "quota", parent: "unifiedStorageQuota", target: type + (method === "POST" ? "CollectionResponse" : "") },
          ["storage.settings.quota.ListServices"]);
      }
    }
  }
}
verifyRoutes(routes, "abcaa1e39db602d9944c79ea7c759098297c8118b2a578c81fc7b3e575ba3238");

export function accountDisposition(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule) return;
  assert(row.kind === "operation" && row.topic === "Cross-workload review" &&
    routes.get(row.version + " " + row.method + " " + row.path) === row.id, "review account route " + row.id);
  const url = input.operationEvidence?.get(row.id)?.url;
  assert(!row.documentation.length && !row.scopes.length && (!url || rule.action) &&
    !documented.has(requestKey(row.version, row.method + " " + row.path)), "review account reference " + row.id);
  const model = input.models?.get(row.id);
  const named = (type?: string) => type && "microsoft.graph." + type;
  assert(model && model.parent === named(rule.parent) && model.target === named(rule.target), "review account model " + row.id);
  if (row.method === "PATCH" || rule.task === "quota" && row.method === "POST") {
    const type = named(rule.task === "quota" ? "serviceStorageQuotaBreakdown" : rule.target);
    assert(model.request === type && model.response === type, "review account mutation " + row.id);
  }
  const { resource, methods, readOnlyUserLink, api, deniedApi, exclusion } = platformEvidence(input, row);
  function fields(slug: string, names: string[], readOnly: boolean) {
    const page = input.resourcePages?.get(row.version + ":resources/" + slug + ".md");
    const table = page?.split("## Properties")[1]?.split("## ")[0]?.split("\n").filter(line => /^\|\s*[a-z]/.test(line));
    assert.deepEqual(table?.map(line => line.split("|")[1]?.trim()), names, "review account fields " + slug);
    if (readOnly) assert(table?.every(line => line.includes("Read-only.")), "review account mutability " + slug);
  }
  switch (rule.task) {
    case "owner":
      resource("group", "The owners of the group who can be users or service principals.");
      api("group-list-owners", "GET /groups/{}/owners",
        ["Directory.Read.All", "Group.Read.All", "Group.ReadWrite.All", "GroupMember.Read.All", "GroupMember.ReadWrite.All"]);
      return exclusion("Group owners can be users or service principals. A cast to " +
        row.path.split("graph.")[1]?.split("/")[0] + " cannot identify an owner, including for a cast-specific count.");
    case "quota":
      resource("unifiedstoragequota", "The breakdown of services contributing to the user's quota usage.");
      resource("servicestoragequotabreakdown", "(../api/unifiedstoragequota-list-services.md)",
        "(../api/servicestoragequotabreakdown-get.md)", "The number of bytes this service breakdown is consuming.");
      methods("servicestoragequotabreakdown", "unifiedstoragequota-list-services", "servicestoragequotabreakdown-get");
      fields("servicestoragequotabreakdown", ["displayName", "id", "manageWebUrl", "used"], true);
      deniedApi("unifiedstoragequota-list-services", "GET /me/settings/storage/quota/services");
      deniedApi("servicestoragequotabreakdown-get", "GET /me/settings/storage/quota/services/{}");
      return exclusion("Every field of the service usage breakdown is read-only. The generated " + row.method +
        " would change a measured contribution to storage usage. Quota reads and storage management are distinct.");
    case "governance": {
      const path = row.path.replace("{user-id}", "{}");
      readOnlyUserLink("dataSecurityAndGovernance", "userDataSecurityAndGovernance");
      resource("entity", "The unique identifier for an entity. Read-only.");
      resource("datasecurityandgovernance", "entry point for Microsoft Purview data security and governance features.");
      resource("userdatasecurityandgovernance", "The unique ID of the data security and governance stream.",
        "(../api/userdatasecurityandgovernance-processcontent.md)", "(../api/userprotectionscopecontainer-compute.md)");
      // The v1.0 resource links compute in Relationships. Beta lists both methods together.
      methods("userdatasecurityandgovernance", "userdatasecurityandgovernance-processcontent",
        ...(row.version === "beta" ? ["userprotectionscopecontainer-compute"] : []));
      methods("userprotectionscopecontainer", "userprotectionscopecontainer-compute");
      fields("userdatasecurityandgovernance", ["id"], false);
      api("userdatasecurityandgovernance-processcontent", "POST " + path + "/processContent", ["Content.Process.All", "Content.Process.User"]);
      api("userprotectionscopecontainer-compute", "POST " + path + "/protectionScopes/compute",
        ["ProtectionScopes.Compute.All", "ProtectionScopes.Compute.User"]);
      return exclusion("This targets the read-only Purview service entry point itself, whose only field is its inherited ID. " +
        "The user's content processing and policy checks are separate actions.");
    }
    case "policy":
      readOnlyUserLink("solutions", "userSolutionRoot");
      resource("usersolutionroot", "The working time schedule entity associated with the solution.");
      resource("workingtimeschedule", "Trigger the policies associated with the start of working hours for a specific user.",
        "Trigger the policies associated with the end of working hours for a specific user.");
      methods("workingtimeschedule", "workingtimeschedule-get", "workingtimeschedule-startworkingtime", "workingtimeschedule-endworkingtime");
      fields("usersolutionroot", ["id"], true);
      fields("workingtimeschedule", ["id"], true);
      for (const action of ["startWorkingTime", "endWorkingTime"]) {
        const slug = "workingtimeschedule-" + action.toLowerCase();
        resource("workingtimeschedule", "(../api/" + slug + ".md)");
        deniedApi(slug, "POST /users/{}/solutions/workingTimeSchedule/" + action);
        if (rule.action === action) {
          const view: string = row.version === "beta" ? "beta" : "1.0";
          assert.equal(url, "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-" + view,
            "review policy action link " + row.id);
        }
      }
      return exclusion(rule.action
        ? "The linked " + rule.action + " policy trigger explicitly denies delegated work accounts. /me requires delegation."
        : "This changes the read-only policy trigger container itself. The only field is a read-only identifier. " +
          "The start and end policy actions deny work-account delegation and are separate from setting calendar hours.");
  }
}
