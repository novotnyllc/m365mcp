import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

type Proof = ReturnType<typeof platformEvidence>;
type Rule = {
  topic: string; parent: string; target: string; keep: string[];
  verify: (proof: Proof, page: (name: string) => string, method: string) => string;
};
const rules = new Map<string, Rule>();
const routes = new Map<string, string>();
const verbs = { POST: "Create", PATCH: "Update", DELETE: "Delete" } as const;
type Verb = keyof typeof verbs;

for (const version of ["v1.0", "beta"]) {
  function add(path: string, property: string, verb: Verb, collection: boolean, rule: Rule) {
    const prefix = path.split("/").filter(p => p && !p.startsWith("{")).join(".");
    const operation = verbs[verb] + property.charAt(0).toUpperCase() + property.slice(1);
    const id = version + ":" + prefix + "." + operation;
    const suffix = collection && verb !== "POST" ? "/{" + rule.target + "-id}" : "";
    const key = version + " " + verb + " " + path + "/" + property + suffix;
    assert(!rules.has(id) && !routes.has(key));
    rules.set(id, rule);
    routes.set(key, id);
  }

  // These four collections (plus assigned tasks in beta) are explicit
  // read-only relationships. Item updates can be distinct from editing
  // membership, so do not extend the collection rule to PATCH.
  function planner(path: string, parent: string, property: "tasks" | "buckets" | "plans", listPath: string, listId: string) {
    const name = property.charAt(0).toUpperCase() + property.slice(1);
    const target = "planner" + name.slice(0, -1);
    const owner = parent.toLowerCase();
    const list = owner + "-list-" + property;
    const topic = path.startsWith("/teamwork/") ? "Teams" : "Tasks";
    for (const method of ["POST", "DELETE"] as const) {
      const create = method === "POST";
      const write = create ? "planner-post-" + property : target.toLowerCase() + "-delete";
      const request = method + " /planner/" + property + (create ? "" : "/{}");
      add(path, property, method, true, {
        topic, parent, target, keep: [listId, "planner." + verbs[method] + name],
        verify({ resource, api }, page) {
          const relationship = page(owner).split("\n").filter(line => line.startsWith("|" + property + "|"));
          assert(relationship.length === 1 && relationship[0]?.startsWith("|" + property + "|[" + target + "](") &&
            relationship[0].includes(" collection|") && relationship[0].includes("Read-only. Nullable."),
            "review Planner relationship " + parent + "." + property);
          resource(owner, "(../api/" + list + ".md)");
          resource(target.toLowerCase(), "(../api/" + write + ".md)");
          api(list, "GET " + listPath, ["Group.Read.All", "Group.ReadWrite.All", "Tasks.Read", "Tasks.ReadWrite"]);
          api(write, request, ["Group.ReadWrite.All", "Tasks.ReadWrite"]);
          return "Planner marks " + parent + "." + property + " read-only. The generated " + method +
            " would change that collection. The documented resource operation is " + request + ".";
        },
      });
    }
  }
  planner("/groups/{group-id}/planner", "plannerGroup", "plans", "/groups/{}/planner/plans", "groups.planner.ListPlans");
  const owners = ["", "/groups/{group-id}", "/me", "/users/{user-id}"];
  if (version === "beta") {
    for (const owner of ["/me", "/users/{user-id}"]) {
      planner(owner + "/planner", "plannerUser", "tasks", owner === "/me" ? "/me/planner/tasks" : "/users/{}/planner/tasks",
        owner === "/me" ? "me.planner.ListTasks" : "users.planner.ListTasks");
    }
    for (const team of ["/teams/{team-id}", "/groups/{group-id}/team"]) {
      owners.push(team + "/channels/{channel-id}", team + "/primaryChannel");
    }
    owners.push("/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}");
  }
  for (const owner of owners) {
    const plan = owner + "/planner/plans/{plannerPlan-id}";
    planner(plan, "plannerPlan", "tasks", "/planner/plans/{}/tasks", "planner.plans.ListTasks");
    planner(plan, "plannerPlan", "buckets", "/planner/plans/{}/buckets", "planner.plans.ListBuckets");
    planner(plan + "/buckets/{plannerBucket-id}", "plannerBucket", "tasks", "/planner/buckets/{}/tasks", "planner.buckets.ListTasks");
  }
  planner("/planner/buckets/{plannerBucket-id}", "plannerBucket", "tasks", "/planner/buckets/{}/tasks", "planner.buckets.ListTasks");

  const sites = ["/sites/{site-id}", "/groups/{group-id}/sites/{site-id}"];
  for (const path of [...sites, "/drives/{drive-id}/items/{driveItem-id}"]) {
    const drive = path.startsWith("/drives/");
    const topic = drive ? "Files" : "SharePoint";
    const prefix = drive ? "drives.items" : "sites";
    const base = drive ? "/drives/{}/items/{}" : "/sites/{}";
    const interval = drive ? "drives.drive.items.driveItem.getActivitiesByInterval" : "sites.site.getActivitiesByInterval";
    const keep = [prefix + ".GetAnalytics", prefix + ".analytics.ListItemActivityStats",
      prefix + ".analytics.itemActivityStats.ListActivities"];
    if (version === "v1.0") {
      keep.push(prefix + ".analytics.GetAllTime", prefix + ".analytics.GetLastSevenDays", interval + "-4c35", interval + "-ad27",
        "api/itemactivitystat-getactivitybyinterval.md#GET " + base + "/getActivitiesByInterval(startDateTime={},endDateTime={},interval={})");
    } else {
      keep.push(interval, "api/itemactivity-getbyinterval.md#GET " + base + "/getActivitiesByInterval(startDateTime={},endDateTime={},interval={})");
    }
    const verify = report(version, base);
    for (const method of ["POST", "PATCH", "DELETE"] as const) {
      if (method !== "POST") add(path, "analytics", method, false, { topic, parent: drive ? "driveItem" : "site", target: "itemAnalytics", keep, verify });
      add(path + "/analytics", "itemActivityStats", method, true, { topic, parent: "itemAnalytics", target: "itemActivityStat", keep, verify });
      add(path + "/analytics/itemActivityStats/{itemActivityStat-id}", "activities", method, true,
        { topic, parent: "itemActivityStat", target: "itemActivity", keep, verify });
    }
  }

  for (const list of [...sites.map(s => s + "/lists/{list-id}"), "/drives/{drive-id}/list", "/shares/{sharedDriveItem-id}/list"]) {
    const topic = sites.some(s => list.startsWith(s + "/")) ? "SharePoint" : "Files";
    const path = list + "/items/{listItem-id}";
    const keep = ["sites.lists.items.ListVersions", "sites.lists.items.GetVersions", "sites.lists.items.UpdateFields",
      "sites.site.lists.list.items.listItem.versions.listItemVersion.restoreVersion"];
    // Deleting a version is a separate lifecycle question. A previous
    // version's values, in contrast, are a snapshot of a past edit.
    for (const method of ["POST", "PATCH"] as const) {
      add(path, "versions", method, true, { topic, parent: "listItem", target: "listItemVersion", keep, verify: history });
    }
    for (const method of ["PATCH", "DELETE"] as const) {
      add(path + "/versions/{listItemVersion-id}", "fields", method, false,
        { topic, parent: "listItemVersion", target: "fieldValueSet", keep, verify: history });
    }
  }
}
verifyRoutes(routes, "8d882bcaaf71114ee644148e25bf3808b92fc751ecfd04bd8a09d0dd1d27a247");

function table(page: string, section: string) {
  const tables = page.split("## " + section + "\n");
  assert(tables.length === 2 && tables[1], "review resource section " + section);
  return tables[1].split(/^## /m)[0]?.split("\n").filter(line => line.startsWith("|")).slice(2) ?? [];
}

function readOnly(page: string, names: string[]) {
  const properties = table(page, "Properties");
  assert.deepEqual(properties.map(line => line.split("|")[1]?.trim().replaceAll("*", "")).sort(), names.sort(), "review output properties");
  assert(properties.every(line => line.includes("Read-only.")), "review output mutability");
}

function report(version: string, base: string): Rule["verify"] {
  return ({ resource, api }, page, method) => {
    const interval = version === "beta" ? "itemactivity-getbyinterval" : "itemactivitystat-getactivitybyinterval";
    resource("itemanalytics", "provides analytics about activities that took place on an item.",
      "Analytics over the item's lifespan.", "Analytics for the last seven days.", "[getActivitiesByInterval]: ../api/" + interval + ".md");
    resource("itemactivitystat", "Exposes the **itemActivities** represented in this **itemActivityStat** resource.");
    readOnly(page("itemactivitystat"), ["access", "create", "edit", "delete", "move", "startDateTime", "endDateTime", "incompleteData", "isTrending"]);
    resource("itemactivity", "Identity of who performed the action. Read-only.", "The unique identifier of the activity. Read-only.");
    assert.deepEqual(table(page("itemactivity"), "Methods").map(row => row.split("|")[1]?.trim()),
      ["[List activities](../api/itemactivity-list.md)"], "review activity methods");
    const scopes = ["Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"];
    for (const suffix of version === "beta" ? [""] : ["/allTime", "/lastSevenDays"]) {
      api("itemanalytics-get", "GET " + base + "/analytics" + suffix, scopes);
    }
    api(interval, "GET " + base + "/getActivitiesByInterval(startDateTime={},endDateTime={},interval={})", scopes);
    return "The generated " + method + " targets a report of past activity. Graph returns read-only interval statistics " +
      "and exposes their constituent events for listing.";
  };
}

function history({ resource, api }: Proof, page: (name: string) => string, method: string) {
  resource("listitemversion", "The following tasks are available for listItemVersion resources.",
    "A collection of the fields and values for this version of the list item.", "[version-restore]: ../api/listitemversion-restore.md");
  readOnly(page("listitemversion"), ["id", "lastModifiedBy", "lastModifiedDateTime", "published"]);
  assert.deepEqual(table(page("listitemversion"), "Tasks on ListItemVersion resources").map(row => row.split("|")[1]?.trim()),
    ["[List versions][version-list]", "[Get version][version-get]", "[Restore version][version-restore]"], "review historical version tasks");
  const path = "/sites/{}/lists/{}/items/{}/";
  const scopes = ["Sites.Read.All", "Sites.ReadWrite.All"];
  api("listitem-list-versions", "GET " + path + "versions", scopes);
  api("listitemversion-get", "GET " + path + "versions/{}", scopes);
  api("listitemversion-restore", "POST " + path + "versions/{}/restoreVersion", ["Sites.FullControl.All", "Sites.Manage.All", "Sites.ReadWrite.All"]);
  api("listitem-update", "PATCH " + path + "fields", ["Sites.ReadWrite.All"]);
  return "SharePoint lists, retrieves or restores a previous list item version. The generated " + method +
    " would write the snapshot itself. Field edits target the current list item.";
}

export function projectionMutation(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (row.kind !== "operation" || !rule || rule.topic !== row.topic || row.id !== row.version + ":" + row.operationId || row.documentation.length ||
      row.scopes.length || !input.resourcePages || !input.models || input.operationEvidence?.get(row.id)?.url ||
      routes.get(row.version + " " + row.method + " " + row.path) !== row.id ||
      documented.has(requestKey(row.version, row.method + " " + row.path))) return;
  const model = input.models.get(row.id);
  const type = "microsoft.graph." + rule.target;
  const body = row.method === "DELETE" ? undefined : type;
  assert(model?.parent === "microsoft.graph." + rule.parent && model.request === body && model.response === body &&
    model.target === type + (row.method === "POST" ? "CollectionResponse" : ""), "review projection model " + row.id);
  const proof = platformEvidence(input, row);
  const pages = input.resourcePages;
  return proof.exclusion(rule.verify(proof, slug => pages.get(row.version + ":resources/" + slug + ".md") ?? "", row.method));
}

export function assertProjectionTasks(decisions: readonly {sourceId: string; kind: string; transportId?: string}[]) {
  const byId = new Map(decisions.map(row => [row.sourceId, row]));
  for (const [source, { keep }] of rules) {
    if (byId.get(source)?.kind !== "excluded") continue;
    for (const op of keep) {
      const id = source.split(":")[0] + ":" + op;
      const row = byId.get(id);
      assert(row && (row.kind === "pending" || (row.kind !== "excluded" && row.transportId)), "missing projection counterpart " + id);
    }
  }
}
