import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { assertReadOnlyNavigation } from "../eligibility-readonly.ts";
import { plannerChanges } from "../../../packages/graph/src/changes/planner.ts";
import { changes } from "../../../packages/graph/src/changes/tasks.ts";
import { boardReads } from "../../../packages/graph/src/reads/planner-board.ts";
import { attachmentText, heldTaskReads, membershipPlans, plannerRequirements, personalActivity, reads } from "../../../packages/graph/src/reads/tasks.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Evidence, Family, Rule, Source } from "../families.ts";

type Routes = Map<string, Family>;
type Writes = { create?: string; update?: string; remove?: string };
const edit = { update: "update", remove: "delete" };
const crud = { create: "create", ...edit };
const taskWrites = { create: "create or assign", update: "edit, complete, move or reassign", remove: "delete" };

// Expand only the reviewed resource shapes. Keep the parent selector even for nested navigation.
function branch(routes: Routes, root: string, target: string) {
  function add(method: string, path: string, task: string, effect: string, reason?: string) {
    const key = method + " " + root + path;
    assert(!routes.has(key), "duplicate Tasks route " + key);
    routes.set(key, { task, target, effect, status: "review", reason });
  }
  function item(path: string, name: string, writes?: Writes) {
    add("GET", path, "get " + name, "read");
    if (writes?.update) add("PATCH", path, "update " + name, writes.update);
    if (writes?.remove) add("DELETE", path, "delete " + name, writes.remove);
  }
  function collection(path: string, name: string, writes?: Writes, count = true) {
    add("GET", path, "list " + name + "s", "read");
    if (count) add("GET", path + "/$count", "count " + name + "s", "read");
    if (writes?.create) add("POST", path, "create " + name, writes.create);
    item(path + "/{}", name, writes);
  }
  function delta(path: string, name: string, suffix = "/delta()") {
    add("GET", path + suffix, "track changes to " + name, "read", suffix === "/delta"
      ? "Verify the documented delta path, filter, delegated scope and cursor binding."
      : "Verify the generated delta() path independently of the documented delta form.");
  }
  return { add, item, collection, delta };
}

const todo = new Map<string, Family>();
const retired = new Map<string, Family>();
const planner = new Map<string, Family>();
const unified = new Map<string, Family>();
const roster = new Map<string, Family>();
const scenario = new Map<string, Family>();
const users = [["/me", "signed-in user"], ["/users/{}", "specified user"]] as const;

for (const [user, selector] of users) {
  const lists = "/lists";
  const tasks = "/lists/{}/tasks";
  for (const legacy of [false, true]) {
    const root = user + (legacy ? "/tasks" : "/todo");
    const target = selector + (legacy ? " retired base tasks" : " To Do (list ownership and sharing unresolved)");
    const { add, collection, item, delta } = branch(legacy ? retired : todo, root, target);
    collection(lists, "task list", { ...crud, remove: "delete list and tasks" }, !legacy);
    collection(tasks, "task", { ...crud, update: "edit or complete" }, !legacy);
    collection(tasks + "/{}/checklistItems", "task checklist item", crud, !legacy);
    collection(tasks + "/{}/linkedResources", "task reference", crud, !legacy);
    for (const [path, name] of [[lists, "list"], [tasks, "task"]] as const) {
      delta(path, name + "s", "/delta");
      if (!legacy) {
        delta(path, name + "s");
        collection(path + "/{}/extensions", name + " extension", crud);
      } else if (user === "/users/{}") {
        add("POST", path + "/{}/extensions", "create " + name + " extension", "create");
        item(path + "/{}/extensions/{}", name + " extension", edit);
      }
    }
    if (legacy) {
      item("/alltasks/{}", "task across lists", { ...edit, update: "edit or complete" });
      add("POST", "/alltasks/{}/move", "move task across lists", "move");
      add("POST", tasks + "/{}/move", "move task from selected list", "move");
      continue;
    }
    item("", "To Do context", edit);
    if (user === "/users/{}") {
      add("PATCH", tasks, "resolve conflicting list update", "unresolved write",
        "The list update reference targets the task collection. Verify the path and bulk impact.");
    }
    const task = tasks + "/{}";
    collection(task + "/attachments", "task attachment", { create: "upload", remove: "delete" });
    collection(task + "/attachmentSessions", "attachment upload session", edit);
    add("POST", task + "/attachments/createUploadSession", "start attachment upload", "create upload session");
    for (const [path, name] of [["/attachments/{}/$value", "attachment"], ["/attachmentSessions/{}/content", "staged upload"]] as const) {
      add("GET", task + path, "download " + name + " content", "read");
      add("PUT", task + path, "replace " + name + " content", "overwrite");
      add("DELETE", task + path, "delete " + name + " content", "delete");
    }
  }
}

const comments = { create: "post", update: "edit post", remove: "delete post" };
function plannerTasks(root: string, target: string, business = false) {
  const { add, collection, item, delta } = branch(business ? scenario : planner, root, target);
  collection("/tasks", "task", taskWrites);
  if (!business) delta("/tasks", "tasks");
  item("/tasks/{}/details", "task details, checklist and references", edit);
  item("/tasks/{}/assignedToTaskBoardFormat", "assignee board format", edit);
  item("/tasks/{}/bucketTaskBoardFormat", "bucket board format", edit);
  item("/tasks/{}/progressTaskBoardFormat", "progress board format", edit);
  collection("/tasks/{}/messages", "task comment", comments);
  add("POST", "/tasks/{}/messages/{}/setReaction", "react to task comment", "post reaction");
  add("POST", "/tasks/{}/messages/{}/unsetReaction", "remove task comment reaction", "remove reaction");
}

function plannerBuckets(root: string, target: string) {
  const { collection, delta } = branch(planner, root, target);
  collection("/buckets", "bucket", crud);
  delta("/buckets", "buckets");
  plannerTasks(root + "/buckets/{}", target + " bucket");
}

const channels = [
  ["/groups/{}/team", "group team"],
  ["/teams/{}", "team"],
  ["/teamwork/teamTemplates/{}/definitions/{}/teamDefinition", "team template definition"],
] as const;
const selectors = new Map<string, string>([["", "direct"], ["/groups/{}", "group"], ...users]);
for (const [path, name] of channels) {
  selectors.set(path + "/channels/{}", name + " channel");
  selectors.set(path + "/primaryChannel", name + " primary channel");
}
for (const [path, name] of selectors) {
  const root = path + "/planner";
  const user = users.some(([prefix]) => path === prefix);
  const target = name + " Planner";
  const { item, collection, delta } = branch(planner, root, target);
  item("", user ? "Planner preferences" : "Planner context", path ? edit : { update: "update" });
  collection("/plans", user ? "shared plan" : "plan", { ...crud, update: "edit or label", remove: "delete plan and tasks" });
  delta("/plans", "plans");
  if (path === "/groups/{}") delta("/plans", "group plans", "/delta");
  if (user || !path) {
    const tasks = target + (user ? " assignments" : " tasks by plan filter or task ID");
    plannerTasks(root, tasks);
    if (path !== "/users/{}") branch(planner, root, tasks).delta("/tasks", "tasks", "/delta");
  }
  if (user) {
    collection("/myDayTasks", "My Day task");
    collection("/favoritePlans", "favorite plan");
    collection("/recentPlans", "recent plan");
    collection("/rosterPlans", "roster membership plan");
    collection("/all", "subscribed change record", crud);
    delta("/all", "subscribed Planner objects");
    delta("/all", "subscribed Planner objects", "/delta");
  }
  const plan = root + "/plans/{}";
  const parent = target + (user ? " shared plan" : " plan");
  const nested = branch(planner, plan, parent);
  nested.item("/details", "plan details", { ...edit, update: "edit or share" });
  nested.collection("/historyItems", "task history record", crud);
  nested.collection("/goals", "plan goal");
  nested.add("GET", "/getUsageRights()", "get plan usage rights", "read");
  nested.add("POST", "/moveToContainer", "move plan to group", "move and change access",
    "Verify user source, group destination, access changes and write permission despite the read scope hint.");
  nested.add("POST", "/archive", "archive plan", "archive");
  nested.add("POST", "/unarchive", "restore archived plan", "restore");
  nested.add("POST", "/extendExpiry", "extend plan expiry", "extend retention");
  plannerTasks(plan, parent);
  plannerBuckets(plan, parent);

  const v2 = branch(unified, root, name + " Planner Unified");
  v2.collection("/plans_v2", "plan", path ? undefined : {
    create: "create or share", update: "edit, label or share", remove: "delete plan and tasks",
  });
  if (user || !path) {
    v2.collection("/tasks_v2", user ? "assigned task" : "task", path ? undefined : {
      ...taskWrites, update: "edit, complete or move",
    });
    const planV2 = branch(unified, root + "/plans_v2/{}", name + " Planner Unified plan");
    planV2.collection("/contexts", "plan context", path ? undefined : crud, !path);
    planV2.collection("/customFieldDefinitions", "custom field definition", undefined, !path);
    planV2.collection("/dependencies", "task dependency link", undefined, !path);
    planV2.collection("/goals", "goal", undefined, !path);
    planV2.collection("/historyItems", "history record", undefined, !path);
    if (!path) {
      planV2.collection("/links", "plan reference", crud);
      planV2.collection("/tasks", "plan task");
      planV2.collection("/buckets", "bucket", crud);
    } else {
      planV2.collection("/customFieldDefinitions/{}/choiceOptions", "custom field choice", undefined, false);
      planV2.item("/links/{}", "plan reference");
      if (path === "/users/{}") {
        planV2.add("GET", "/links", "list plan references", "read");
        planV2.add("GET", "/goals/{}/tasks", "list goal tasks", "read");
      }
    }
    const task = branch(unified, root + (path ? "/plans_v2/{}/tasks/{}" : "/tasks_v2/{}"),
      name + " Planner Unified " + (path ? "plan task" : "task"));
    for (const [suffix, label, effects] of [
      ["/checklist", "checklist item", crud], ["/links", "task reference", crud],
      ["/customFieldValues", "custom field value", crud], ["/messages", "task comment", comments],
      ["/userAssignments", "task assignment", { create: "assign", update: "reassign", remove: "unassign" }],
    ] as const) {
      if (!path) task.collection(suffix, label, effects);
      else {
        task.item(suffix + "/{}", label);
        if (path === "/users/{}" && suffix !== "/messages") task.add("GET", suffix, "list " + label + "s", "read");
      }
    }
  }
}

plannerBuckets("/planner", "direct Planner");
const direct = branch(planner, "/planner", "direct Planner");
direct.add("GET", "/plans/{}/getUsageRights", "get plan usage rights", "read");
direct.delta("/plans/{}/buckets", "plan buckets", "/delta");
direct.collection("/goals", "goal", crud);
direct.collection("/goals/{}/tasks", "goal task");
branch(planner, "/drive/root/createdByUser/planner", "drive root creator Planner")
  .add("GET", "/plans", "list shared plans", "read");

const rosters = branch(roster, "/planner", "Planner roster");
rosters.collection("/rosters", "roster", { ...crud, remove: "delete roster, plan and tasks" });
rosters.collection("/rosters/{}/members", "roster member", {
  create: "add member", update: "change membership", remove: "remove member with possible last-member cascade",
});
rosters.collection("/rosters/{}/plans", "roster plan");
rosters.delta("/rosters/{}/plans", "roster plans", "/delta");
rosters.add("POST", "/rosters/{}/assignSensitivityLabel", "label roster", "change sensitivity");

const business = "/solutions/businessScenarios/{}/planner";
const config = branch(scenario, business, "business scenario Planner by ID");
config.item("", "scenario Planner settings", edit);
config.item("/planConfiguration", "plan configuration", edit);
config.item("/taskConfiguration", "task configuration", edit);
config.collection("/planConfiguration/localizations", "plan localization", crud);
config.add("POST", "/getPlan", "get or provision scenario plan", "create if absent",
  "A missing plan is created even though the reference lists a read permission.");
plannerTasks(business, "business scenario Planner tasks", true);
const named = branch(scenario, "/solutions/businessScenarios(uniqueName='{}')/planner", "business scenario Planner by unique name");
named.add("PATCH", "/planConfiguration", "update plan configuration", "update");
named.add("GET", "/planConfiguration/localizations", "list plan localizations", "read");

// A read-only navigation alone does not rule out a supported mutation on its
// target. Each exclusion also needs the target's complete method table, a
// matching parent model and no contradictory API, parameter or permission pin.
const formats = new Map([
  ["assignedToTaskBoardFormat", "plannerAssignedToTaskBoardTaskFormat"],
  ["bucketTaskBoardFormat", "plannerBucketTaskBoardTaskFormat"],
  ["progressTaskBoardFormat", "plannerProgressTaskBoardTaskFormat"],
  ["details", "plannerTaskDetails"],
]);

function generatedNavigation(row: Source, key: string) {
  if (row.kind !== "operation" || row.topic !== "Tasks" || row.documentation.length || row.scopes.length ||
      row.id !== row.version + ":" + row.operationId) return;
  // The Unified overview explicitly distinguishes deep inserts from standalone
  // CRUD. A custom value on task creation does not prove a standalone POST.
  if (row.version === "beta" && unified.has(key)) {
    const action = { POST: "Create", PATCH: "Update", DELETE: "Delete" }[row.method];
    if (!action) return;
    for (const [property, resource] of [["messages", "plannerChatMessage"], ["customFieldValues", "customFieldValue"]] as const) {
      const item = action === "Create" ? "" : "/{" + resource + "-id}";
      if (row.path === "/planner/tasks_v2/{task-id}/" + property + item &&
          row.operationId === "planner.tasks_v2." + action + property[0]?.toUpperCase() + property.slice(1)) {
        return { parent: "task", property, resource, methods: ["task-list-" + property.toLowerCase(), resource.toLowerCase() + "-get"] };
      }
    }
  }
  if (!planner.has(key)) return;
  if (row.version === "beta" &&
      (row.method === "POST" && key.endsWith("/plans/{}/historyItems") && row.operationId.endsWith(".CreateHistoryItems") ||
       row.method === "PATCH" && key.endsWith("/plans/{}/historyItems/{}") && row.operationId.endsWith(".UpdateHistoryItems") ||
       row.method === "DELETE" && key.endsWith("/plans/{}/historyItems/{}") && row.operationId.endsWith(".DeleteHistoryItems"))) {
    return { parent: "plannerPlan", property: "historyItems", resource: "plannerHistoryItem", methods: ["plannerplan-list-historyitems"] };
  }
  if (row.method !== "DELETE" || !["v1.0", "beta"].includes(row.version)) return;
  const property = key.split("/").at(-1);
  if (!property || !row.operationId.endsWith(".Delete" + property[0]?.toUpperCase() + property.slice(1))) return;
  const plan = key.endsWith("/plans/{}/details");
  const resource = plan ? "plannerPlanDetails" : key.endsWith("/tasks/{}/" + property) && formats.get(property);
  if (!resource) return;
  const slug = resource.toLowerCase();
  return { parent: plan ? "plannerPlan" : "plannerTask", property, resource, methods: [slug + "-get", slug + "-update"] };
}

function routeKey(row: Source) {
  return row.method + " " + row.path?.replace(/\{[\w-]*\}/g, "{}");
}

export function assertEvidence(evidence: Evidence) {
  const pins = JSON.parse(readFileSync(join(import.meta.dirname, "../../../packages/graph/openapi.lock"), "utf8"));
  assert.equal(pins.docs.sha256, "5f9947f3960628796f9ca54fb3b0f84f9e4bd89fe1e78f0d4a5536f078eb0f96",
    "review Planner relationship and method evidence for the new documentation archive");
  assert.equal(pins.metadata.commit, "3b4f454d217534ce29fe01d4132dd17a3ce3f415",
    "review Planner generated routes for the new metadata revision");
  for (const version of ["v1.0", "beta"]) {
    const page = version + ":api/taskfileattachment-get.md";
    assert(evidence.apiRequests?.get(page)?.has("GET /me/todo/lists/{}/tasks/{}/attachments/{}/$value") &&
      evidence.pageScopes.get(page)?.includes("Tasks.Read"), "missing delegated raw To Do attachment route");
  }
  assert(evidence.apiRequests?.get("beta:api/plannertaskdetails-get.md")?.has("GET /planner/tasks/{}/details") &&
    evidence.models?.get("beta:planner.tasks.GetDetails")?.response === "microsoft.graph.plannerTaskDetails",
  "missing beta task details model");
  const properties = [
    ["plannertaskdetails", "completionRequirements", "[plannerTaskCompletionRequirementDetails](plannertaskcompletionrequirementdetails.md)"],
    ["plannertaskcompletionrequirementdetails", "checklistRequirement", "[plannerChecklistRequirement](plannerchecklistrequirement.md)"],
    ["plannertaskcompletionrequirementdetails", "approvalRequirement", "[plannerApprovalRequirement](plannerapprovalrequirement.md)"],
    ["plannerchecklistrequirement", "requiredChecklistItemIds", "String collection"],
    ["plannerapprovalrequirement", "isApprovalRequired", "Boolean"],
    ["plannerchecklistitem", "lastModifiedDateTime", "DateTimeOffset"],
    ["plannerexternalreference", "lastModifiedDateTime", "DateTimeOffset"],
  ] as const;
  for (const [page, name, type] of properties) {
    const rows = evidence.resourcePages?.get("beta:resources/" + page + ".md")?.split(/\r?\n/)
      .map(row => row.split("|").map(cell => cell.trim())).filter(row => row[1] === name);
    assert(rows?.length === 1 && rows[0]?.[2] === type, "changed beta Planner property " + page + "." + name);
  }
  const held = new Set(heldTaskReads.map(read => read.right.id));
  const sources = new Map(evidence.sources.map(row => [row.id, row]));
  const checked: string[] = [];
  for (const proof of resolutions) {
    if (proof.kind === "excluded" || !held.has(proof.transportId)) continue;
    const row = sources.get(proof.sourceId);
    const page = proof.version + ":api/" + proof.documentation + ".md";
    const request = "GET " + proof.path.replace(/\{[\w-]+\}/g, "{}");
    assert(row?.topic === "Tasks" && row.method === "GET" && row.path === proof.path && row.scopes.includes(proof.scope) &&
      evidence.pageScopes.get(page)?.includes(proof.scope) && evidence.apiRequests?.get(page)?.has(request),
    "unverified held Tasks route " + proof.sourceId);
    const metadata = row.kind === "operation" ? [row.operationId, row.selector, row.body, row.parameters] : [row.request];
    checked.push(JSON.stringify([row.id, row.path, row.scopes, metadata, evidence.models?.get(row.id), proof.transportId,
      proof.documentation, proof.scope, proof.paging, proof.preconditions, proof.projection]));
  }
  assert.equal(createHash("sha256").update(JSON.stringify(checked.sort())).digest("hex"),
    "062a2158968f2dcedfcb8f6563cfe70aad07fb13decc097a6af3d856179bddb2", "held Tasks route, model, scope or projection changed");
  const reviewed: string[] = [];
  for (const row of evidence.sources) {
    if (row.kind !== "operation" || row.topic !== "Tasks") continue;
    const expected = generatedNavigation(row, routeKey(row));
    if (!expected) continue;
    assertReadOnlyNavigation(evidence, row, expected);
    reviewed.push(JSON.stringify([row.id, row.version, row.operationId, row.method, row.path, row.parameters, row.documentation, row.scopes]));
  }
  assert.equal(reviewed.length, 194, "Planner generated navigation count changed");
  assert.equal(createHash("sha256").update(JSON.stringify(reviewed.sort())).digest("hex"),
    "bdc0f26d11c5d2098d05c22988c3e01af37da15f6a157c7453b45c1b7ccfc01b", "Planner navigation evidence changed");
}

function rule(id: string, routes: Routes): Rule {
  return { id, classify(row) {
    if (!row.method || !row.path) return;
    const key = routeKey(row);
    const family = routes.get(key);
    if (!family) return;
    if (routes === retired) {
      if (row.version !== "beta" || row.kind !== "documentation") return;
      return { ...family, status: "excluded", reason: "The retired baseTask API stopped returning data.",
        evidence: "https://learn.microsoft.com/en-us/graph/api/resources/tasks-overview?view=graph-rest-beta&preserve-view=true" };
    }
    const navigation = (routes === planner || routes === unified) && generatedNavigation(row, key);
    if (navigation) {
      const { parent, property, resource, methods } = navigation;
      return { ...family, status: "excluded",
        reason: parent + "." + property + " is read-only. The " + resource + " method table lists only " +
          methods.join(" and ") + ". No standalone delegated " + row.method + " is documented for this relationship.",
        evidence: "https://learn.microsoft.com/en-us/graph/api/resources/" + resource.toLowerCase() +
          "?view=graph-rest-" + row.version + (row.version === "beta" ? "&preserve-view=true" : "") + "#methods" };
    }
    if (family.reason) return family;
    if (routes === planner && row.version === "v1.0") {
      const effect = row.method === "PATCH" && key.endsWith("/plans/{}") ? "rename" : family.effect;
      return { ...family, effect, reason: "Basic plans only. Verify the exact delegated route and container access." };
    }
    if (routes === planner && key.includes("/historyItems") && row.method !== "GET") {
      return { ...family, reason: "Generated history mutations lack support from the task history read reference." };
    }
    if (routes === unified) {
      return { ...family, reason: "Verify plan type, premium availability and delegated support separately from Basic." };
    }
    if (row.kind === "documentation") return { ...family, reason: "Verify this documented path independently of generated routes." };
    if (!row.scopes.length) return { ...family, reason: "No delegated scope verified for this operation or navigation path." };
    if (routes === planner || routes === scenario) {
      if ((row.method === "POST" && key.endsWith("/tasks")) || (row.method === "PATCH" && key.endsWith("/tasks/{}"))) {
        return { ...family, reason: "Separate assignee changes and possible notifications from ordinary task edits." };
      }
    }
    if (routes === todo && key.endsWith("/lists/{}") && row.method === "DELETE") {
      return { ...family, reason: "Verify destructive list deletion independently of the Tasks.Read hint." };
    }
    return family;
  } };
}

export const area: Area = { topic: "Tasks", rules: [
  rule("todo", todo), rule("retired-base-tasks", retired), rule("planner", planner),
  rule("planner-unified", unified), rule("rosters", roster), rule("business-scenarios", scenario),
] };

const selections = new Map([...reads, ...boardReads, ...heldTaskReads, attachmentText, plannerRequirements, personalActivity, membershipPlans].map(({ transport }) => [
  transport.operationId.includes(":api/") ? transport.operationId : transport.version + ":" + transport.operationId,
  transport,
]));

function selected(sourceId: string, reason: string): Resolution {
  const transport = selections.get(sourceId);
  assert(transport, "missing reviewed Tasks read " + sourceId);
  const proof = { ...transport, sourceId, transportId: transport.id, reason };
  return sourceId.includes(":api/")
    ? { ...proof, path: transport.path.replace(/\{[\w-]+\}/g, "{}"), kind: "omission" }
    : { ...proof, kind: "selected" };
}

function equivalentRead(sourceId: string, reason: string): Resolution {
  const transport = selections.get(sourceId.replace(/^beta:/, "v1.0:"));
  const scope = ["beta:api/todotasklist-delta.md#GET /me/todo/lists/delta",
    "beta:api/todotasklist-delta.md#GET /users/{}/todo/lists/delta"].includes(sourceId) ? "Tasks.ReadWrite" : "Tasks.Read";
  assert(transport && transport.effect === "read" && transport.scope === scope, "missing stable Tasks read " + sourceId);
  const path = sourceId.includes(":api/") ? transport.path.replace(/\{[\w-]+\}/g, "{}") : transport.path;
  return { ...transport, path, version: "beta", sourceId, transportId: transport.id, kind: "alternate", reason };
}

function change(sourceId: string, familyEffect: string, preflightId: string | readonly string[] | null, op: string, reason: string) {
  const contract = [...changes, ...plannerChanges].find(entry => entry.right.id === op);
  assert(contract, "missing reviewed Tasks change " + op);
  const { transport, preflights } = contract;
  const checks = typeof preflightId === "string" ? [preflightId] : preflightId ?? [];
  assert.equal(checks.length, preflights.length);
  assert(checks.length || op === "tasks.todo.createList");
  return {
    ...transport, kind: "selected" as const, sourceId, familyEffect, transportId: op, reason,
    preflights: preflights.map((read, index) => {
      const sourceId = checks[index];
      assert(sourceId);
      return { ...read, sourceId, transportId: read.id,
        reason: "Verify the selected " + read.documentation + " ID, display fields and available version before " + op + "." };
    }),
  };
}

// Keep the stable compiler, operation-specific guard and verified parent read.
// An alternate accounts for another source and never registers a beta write.
function equivalentChange(sourceId: string, op: string, familyEffect: string, reason: string): Resolution {
  const contract = changes.find(c => c.transport.id === op);
  assert(contract && contract.transport.version === "v1.0" && sourceId === "beta:" + contract.transport.operationId);
  assert(contract.preflights.length === 1 && contract.transport.scope === "Tasks.ReadWrite");
  return { ...contract.transport, sourceId, transportId: op, kind: "alternate", version: "beta", familyEffect, reason };
}

const todoEdit = ["v1.0:me.todo.lists.UpdateTasks", "edit or complete", "v1.0:me.todo.lists.GetTasks"] as const;
const stepEdit = ["v1.0:me.todo.lists.tasks.UpdateChecklistItems", "update", "v1.0:me.todo.lists.tasks.GetChecklistItems"] as const;
const plannerEdit = ["v1.0:planner.UpdateTasks", "edit, complete, move or reassign", "v1.0:planner.GetTasks"] as const;

const accountPairs = [
  ["users.todo.ListLists", "List names and ownership and sharing flags stay inside the signed-in account."],
  ["users.todo.GetLists", "Require the signed-in account's original list reference."],
  ["users.todo.lists.ListTasks", "Return task summaries only on the selected account list."],
  ["users.todo.lists.GetTasks", "Verify the selected account list and task and check the returned ID."],
  ["users.todo.lists.tasks.ListChecklistItems", "No query parameters. Only the selected account task can issue checklist steps."],
  ["users.todo.lists.tasks.GetChecklistItems", "Check the step ID on the original task and list before returning status and times."],
  ["users.todo.lists.tasks.ListLinkedResources", "Return filtered labels and source apps without destinations."],
  ["users.todo.lists.tasks.GetLinkedResources", "Verify the reference, task and list. Exclude external IDs and destinations."],
  ["users.todo.lists.tasks.ListAttachments", "Only attachment metadata for the account's selected task."],
  ["users.todo.lists.tasks.GetAttachmentsContent", "Require all three account references and the original subject. Accept only complete bounded plain text."],
  ["users.todo.lists.tasks.GetAttachments", "Verify attachment, task and list. Return metadata only."],
  ["api/todotasklist-delta.md#GET /users/{}/todo/lists/delta", "Read list changes with Tasks.ReadWrite and a page preference of ten."],
  ["api/todotask-delta.md#GET /users/{}/todo/lists/{}/tasks/delta", "Require the selected account list, Tasks.Read and separate round and page state."],
  ["users.planner.ListPlans", "Return basic shared plan titles and creation times for this account only."],
  ["users.planner.ListTasks", "Read the signed-in account's assigned task titles, progress and due dates."],
] as const;

export const resolutions: readonly Resolution[] = [
  ...boardReads.flatMap(({ transport }) => [
    selected("v1.0:" + transport.operationId, "Verify the selected Basic task. Return only order availability and any assignee order count."),
    equivalentRead("beta:" + transport.operationId, "Same task, view, Tasks.Read and single format. Neither order hints nor assignee keys leave the service projection."),
  ]),
  ...accountPairs.flatMap(([operation, purpose]) => [
    selected("v1.0:" + operation, "Derive the user solely from the grant. " + purpose),
    equivalentRead("beta:" + operation, "Same user path, delegated minimum, fields, bindings and pagination. " + purpose),
  ]),
  selected("beta:users.GetPlanner", "Use only the authenticated account, matching its returned ID. Omit stale plan names and references."),
  selected("beta:users.planner.ListMyDayTasks", "Use My Day only for the grant subject. No authority over task changes."),
  selected("beta:users.planner.ListFavoritePlans", "Read the signed-in account's current favorite plan summaries without issuing plan selectors."),
  selected("beta:users.planner.ListRecentPlans", "Read only recent plan summaries for the signed-in identity, under a separate history choice."),
  selected("beta:planner.rosters.ListPlans", "Require a roster returned by the account membership list and recheck the container type and ID."),
  selected("beta:api/plannerplan-delta.md#GET /planner/rosters/{}/plans/delta",
    "Check the current roster type and ID on each change and removal. Require the same roster key in the continuation."),
  selected("beta:users.planner.ListRosterPlans", "Use the grant subject only. Verify roster containment and seal containerId for roster plan reads only."),
  selected("v1.0:me.todo.ListLists", "Return ownership and sharing flags on the signed-in user's lists with Tasks.Read."),
  selected("v1.0:me.todo.GetLists", "Recheck a list from that collection by exact ID under the same account."),
  selected("v1.0:me.todo.lists.ListTasks", "Project only task summaries inside the selected list."),
  selected("v1.0:api/todotasklist-delta.md#GET /me/todo/lists/delta",
    "List delta requires Tasks.ReadWrite for GET. Request ten lists per page and isolate temporary removals from list selection."),
  equivalentRead("beta:api/todotasklist-delta.md#GET /me/todo/lists/delta",
    "Same signed-in list delta fields, Tasks.ReadWrite and state tokens. The fixed page preference also meets the beta minimum of ten."),
  selected("v1.0:api/todotask-delta.md#GET /me/todo/lists/{}/tasks/delta",
    "Use the documented To Do delta path with one verified list, Tasks.Read and separate skiptoken and deltatoken state."),
  equivalentRead("beta:api/todotask-delta.md#GET /me/todo/lists/{}/tasks/delta",
    "The beta To Do page has the same list selector, task fields, delegated permission, skiptoken and deltatoken exchange."),
  selected("v1.0:me.todo.lists.GetTasks", "Bind both list and task for a schedule and completion check."),
  selected("v1.0:me.todo.lists.tasks.ListChecklistItems", "The checklist page forbids OData options. Bound and project steps locally."),
  selected("v1.0:me.todo.lists.tasks.ListLinkedResources", "Return names and apps for the selected task without links or external IDs."),
  selected("v1.0:me.todo.lists.tasks.GetAttachmentsContent",
    "The raw content route uses the original file type. Require all three To Do references and accept only bounded plain text."),
  equivalentRead("beta:me.todo.lists.tasks.GetAttachmentsContent",
    "Same signed-in task attachment path, raw original file type, Tasks.Read and protected list, task and file bindings."),
  selected("v1.0:me.todo.lists.tasks.ListAttachments", "Read selected task attachment metadata without content or download paths."),
  selected("v1.0:me.todo.lists.tasks.GetChecklistItems", "Check timing and completion on the exact step under its original list and task."),
  selected("v1.0:me.todo.lists.tasks.GetLinkedResources", "Require the original list, task and reference. Omit destination and external ID."),
  selected("v1.0:me.todo.lists.tasks.GetAttachments", "Bind the file to its task and list. Read only metadata, never the content route."),
  equivalentRead("beta:me.todo.lists.tasks.GetChecklistItems", "Same nested To Do step ID and completion timestamps under Tasks.Read."),
  equivalentRead("beta:me.todo.lists.tasks.GetLinkedResources", "Same reference path, parent bindings, display fields and Tasks.Read."),
  equivalentRead("beta:me.todo.lists.tasks.GetAttachments", "Same To Do attachment metadata path, timestamp, file properties and Tasks.Read."),
  equivalentRead("beta:me.todo.ListLists", "Same mailbox, Tasks.Read, list flags, selection and page controls."),
  equivalentRead("beta:me.todo.GetLists", "Same mailbox and list ID, Tasks.Read, flags and single response."),
  equivalentRead("beta:me.todo.lists.ListTasks", "Same list ID, Tasks.Read, task schedule fields and page controls."),
  equivalentRead("beta:me.todo.lists.GetTasks", "Same nested task ID, Tasks.Read, single schedule and completion projection."),
  equivalentRead("beta:me.todo.lists.tasks.ListChecklistItems", "Same parent pair, Tasks.Read and queryless checklist page."),
  equivalentRead("beta:me.todo.lists.tasks.ListLinkedResources", "Same parent pair, Tasks.Read and paged display and app names."),
  equivalentRead("beta:me.todo.lists.tasks.ListAttachments", "Same parent pair, Tasks.Read and paged name, size and type fields."),
  selected("beta:groups.planner.ListPlans", "Recheck direct Microsoft 365 group membership before and after reading. Match the group container type and ID, and return summaries only."),
  selected("v1.0:groups.planner.ListPlans", "The team resource equates team and group IDs. Match the owner to a joined team before returning basic plan summaries."),
  selected("beta:api/plannerplan-delta.md#GET /groups/{}/planner/plans/delta",
    "Require the joined team and the matching group container. Bind the documented OData group key and delta state to the same group."),
  selected("beta:teams.channels.planner.ListPlans", "Require the joined team and a channel from it. Check the composite teamsChannel key on the queryless response."),
  selected("beta:users.planner.ListPlans_v2", "The documented users path is fixed to the signed-in account. Issue only Unified plan references."),
  selected("beta:users.planner.ListTasks_v2", "Read Unified assignments only for the signed-in account. No user selector or Basic task authority."),
  selected("beta:groups.planner.ListPlans_v2", "Use a joined team as its backing group. Check planContainer.containerId and issue only Unified plan references."),
  selected("beta:teams.channels.planner.ListPlans_v2", "Check the channel reference against its joined team and the Unified container against the selected channel."),
  selected("beta:planner.GetPlans_v2", "The plan resource has a unique ID. Require a sealed Unified plan and recheck its ID on the direct route."),
  selected("beta:planner.plans_v2.ListBuckets", "Bind the immutable planId of every Unified bucket to the original plan. Omit IDs and extensions."),
  selected("beta:planner.plans_v2.ListTasks", "Check the planId for each task before issuing references restricted to Unified tasks."),
  selected("beta:planner.GetTasks_v2", "The task resource has a unique ID. Check it against the Unified reference and retain all upstream read requirements."),
  selected("beta:me.GetPlanner", "Count only returned favorite references. Restrict app-maintained access times to the last day and discard every title and ID."),
  selected("v1.0:me.planner.ListTasks", "Use the assigned-to-me collection directly without returning assignee maps."),
  selected("beta:me.planner.ListMyDayTasks", "Only My Day includes both user selections and due-today tasks."),
  selected("v1.0:me.planner.ListPlans", "Use the signed-in user's shared basic plans as the plan ID source."),
  selected("beta:me.planner.ListFavoritePlans", "Read the signed-in user's favorite plan summaries without issuing plan references."),
  selected("beta:me.planner.ListRecentPlans", "Read the signed-in user's recent plan summaries without issuing plan references."),
  selected("v1.0:planner.GetPlans", "Check the current title and date against the selected shared plan ID."),
  selected("v1.0:planner.plans.GetDetails", "Read only the 25 fixed category descriptions and check the plan ID. Suppress sharing keys."),
  selected("v1.0:planner.GetBuckets", "Use only an existing bucket reference and check the current name against its unique ID."),
  selected("v1.0:planner.plans.ListBuckets", "Bind to that basic plan and check the plan ID on every bucket."),
  equivalentRead("beta:me.planner.ListPlans", "Same shared plans for the signed-in user, Tasks.Read, ID, title, creation time and paging."),
  equivalentRead("beta:planner.GetPlans", "Same direct plan read with its original shared plan ID, title and creation time."),
  equivalentRead("beta:planner.GetBuckets", "Same direct bucket read and name with the original bucket reference."),
  equivalentRead("beta:planner.plans.ListBuckets", "Same plan-bound collection, bucket ID, name, plan ID check and page controls."),
  equivalentRead("beta:me.planner.ListTasks",
    "planneruser-list-tasks returns the same signed-in assignments. Progress and due time wording changes preserve 100% completion and UTC."),
  equivalentRead("beta:planner.plans.ListTasks",
    "plannerplan-list-tasks keeps the same plan selector and planId check, progress semantics, UTC due times and paging."),
  equivalentRead("beta:planner.buckets.ListTasks",
    "plannerbucket-list-tasks keeps the same bucketId check, including case, and the same task summary fields and paging."),
  equivalentRead("beta:planner.plans.GetDetails",
    "plannerplandetails-get keeps the same plan ID and all 25 category labels. The projection omits sharedWith and context details."),
  selected("beta:planner.tasks.GetDetails",
    "The beta task details model adds completionRequirements. Match required checklist IDs locally and omit links, identities, notes and approval data beyond the required flag."),
  selected("v1.0:planner.plans.ListTasks", "Use the plan-specific collection and verify each task's plan ID."),
  selected("v1.0:planner.buckets.ListTasks", "A Planner bucket ID identifies the bucket directly. Verify it on every task."),
  selected("v1.0:planner.GetTasks", "A Planner task ID directly addresses its summary, completion and checklist counts."),
  selected("beta:planner.GetTasks", "Read only assignment counts, matching the signed-in user and assignment times. Suppress all user IDs."),
  selected("beta:planner.plans.ListGoals", "Plan goals expose status and dates independently of task progress."),
  selected("beta:planner.GetGoals", "The goal resource has a unique ID. Accept only a goal from the verified plan collection and check its ID."),
  selected("beta:planner.plans.ListHistoryItems", "Bind plan history to its plan. Project task changes and actor names without identity keys or raw records."),
  selected("beta:api/plannerbucket-delta.md#GET /planner/plans/{}/buckets/delta",
    "Bind the bucket feed to one plan. Only the identical plan may appear in the documented parenthesized continuation."),
  selected("beta:api/plannerplan-getusagerights.md#GET /planner/plans/{}/getUsageRights",
    "Check the plan ID and report sensitivity status and usage flags without deriving access from them."),
  selected("v1.0:planner.ListPlans", "Use the required owner filter with a joined team and verify both owner and group container."),
  equivalentRead("beta:planner.ListPlans", "Same required owner filter, group checks, title and creation time with Tasks.Read."),
  selected("v1.0:planner.ListTasks", "Filter by one basic plan reference and verify planId on each task summary."),
  equivalentRead("beta:planner.ListTasks", "Same delegated filter, plan binding and summary fields. Application-only projection restrictions do not apply."),
  selected("v1.0:planner.ListBuckets", "Use the required planId filter and return only names after rechecking that plan."),
  equivalentRead("beta:planner.ListBuckets", "Same planId filter and member checks. Tasks.Read covers the same bucket name field."),
  selected("beta:planner.ListTasks_v2", "Use one Unified plan as the immutable planId filter. Keep the result separate from basic tasks."),
  selected("beta:planner.ListPlans_v2", "Use the two documented container filters for a joined team's group and verify both on every row."),
  selected("beta:api/plannertask-delta.md#GET /planner/tasks/delta",
    "Require a planId filter from a selected basic plan, the same ID on every change and the exact plan-keyed continuation."),
  selected("beta:api/plannertask-delta.md#GET /me/planner/tasks/delta",
    "Follow only the documented signed-in assignment route. Keep state private and discard details even when the service expands them."),
  selected("v1.0:planner.tasks.GetDetails", "Verify the task ID and project bounded checklist and reference values without exposing map keys."),
  selected("beta:planner.tasks.ListMessages", "Check the parent, restrict skipToken paging and display plain text only from live messages."),
  change("v1.0:me.todo.CreateLists", "create", null, "tasks.todo.createList",
    "Create only a named list in the signed-in account. Require a new ID and matching display name without accepting a parent."),
  change("v1.0:me.todo.UpdateLists", "update", "v1.0:me.todo.GetLists", "tasks.todo.renameList",
    "Update only displayName on the signed-in list route after checking the current name."),
  change("v1.0:me.todo.lists.CreateTasks", "create", "v1.0:me.todo.GetLists", "tasks.todo.createTask",
    "Create one task by title in the verified list. Require its returned title and new ID."),
  { ...change(...todoEdit, "tasks.todo.renameTask", "Change only the task title after rereading its list-bound target."),
    siblings: [change(...todoEdit, "tasks.todo.completeTask", "Set only status to completed after reviewing the prior state.")] },
  change("v1.0:me.todo.lists.DeleteTasks", "delete", "v1.0:me.todo.lists.GetTasks", "tasks.todo.deleteTask",
    "Require the selected task's own ETag for the If-Match header in the delete operation."),
  change("v1.0:me.todo.lists.tasks.CreateChecklistItems", "create", "v1.0:me.todo.lists.GetTasks", "tasks.todo.addStep",
    "Add only a named step to a verified task and require a matching creation receipt."),
  { ...change(...stepEdit, "tasks.todo.renameStep", "Change only the name of the step under the original task and list."),
    siblings: [change(...stepEdit, "tasks.todo.checkStep", "Set only isChecked after reviewing the current step and state.")] },
  change("v1.0:me.todo.lists.tasks.DeleteChecklistItems", "delete", "v1.0:me.todo.lists.tasks.GetChecklistItems",
    "tasks.todo.deleteStep", "The delete metadata exposes If-Match. Reject any step without its own ETag."),
  change("v1.0:planner.UpdatePlans", "rename", "v1.0:planner.GetPlans", "tasks.planner.renamePlan",
    "The plan update reference requires If-Match even though the generated header list omits it. Send title only."),
  change("v1.0:planner.CreateTasks", "create or assign", "v1.0:planner.GetPlans", "tasks.planner.createTask",
    "Bind planId to the verified plan and add only the title. No assignee or bucket input is accepted."),
  change("v1.0:planner.CreateBuckets", "create", "v1.0:planner.GetPlans", "tasks.planner.createBucket",
    "Add a named bucket to the verified plan with the documented fixed order hint. Require the matching plan ID in the receipt."),
  { ...change("v1.0:planner.UpdateBuckets", "update", "v1.0:planner.GetBuckets", "tasks.planner.renameBucket",
    "Check the bucket's own name and ETag and update only name."),
    siblings: [change("v1.0:planner.UpdateBuckets", "update", ["v1.0:planner.GetBuckets", "v1.0:planner.GetBuckets"],
      "tasks.planner.moveBucket", "Verify two buckets on one plan. Derive orderHint from the anchor and verify relative order after the conditional update.")] },
  ...([
    ["Bucket", "moveInBucket", "Require a matching plan and bucket."],
    ["Progress", "moveInProgress", "Require a matching plan and progress group."],
    ["AssignedTo", "moveUnassigned", "Require a matching plan, no assignees and no overrides."],
  ] as const).map(([view, op, reason]) => {
    const get = "v1.0:planner.tasks.Get" + view + "TaskBoardFormat";
    return change("v1.0:planner.tasks.Update" + view + "TaskBoardFormat", "update",
      ["v1.0:planner.GetTasks", get, "v1.0:planner.GetTasks", get], "tasks.planner." + op,
      reason + " Verify both protected tasks, the target format ETag and the resulting relative order against the unchanged anchor.");
  }),
  { ...change("v1.0:planner.tasks.UpdateDetails", "update", ["v1.0:planner.GetTasks", "v1.0:planner.tasks.GetDetails"],
    "tasks.planner.addStep", "Verify the task title and its details ETag. Add only one fresh unchecked entry under a generated key."),
    siblings: [change("v1.0:planner.tasks.UpdateDetails", "update", ["v1.0:planner.GetTasks", "v1.0:planner.tasks.GetDetails"],
      "tasks.planner.checkStep", "Change only the mark of a unique, existing checklist title using the details ETag. Verify the returned and reread checklist.")] },
  { ...change(...plannerEdit, "tasks.planner.renameTask", "Send only title against the verified Planner task ETag."),
    siblings: [change(...plannerEdit, "tasks.planner.completeTask", "Set only percentComplete to 100 under that task's ETag.")] },
  change("v1.0:planner.DeleteTasks", "delete", "v1.0:planner.GetTasks", "tasks.planner.deleteTask",
    "Allow deletion only with separate destructive authority and the task's own If-Match value."),
  equivalentChange("beta:me.todo.UpdateLists", "tasks.todo.renameList", "update",
    "Same list and name preflight, displayName-only PATCH and returned To Do list under Tasks.ReadWrite."),
  equivalentChange("beta:me.todo.lists.CreateTasks", "tasks.todo.createTask", "create",
    "Same verified list, title-only POST and 201 task receipt under Tasks.ReadWrite."),
  equivalentChange("beta:me.todo.lists.DeleteTasks", "tasks.todo.deleteTask", "delete",
    "Same list and task, task preflight, metadata If-Match parameter and empty 204 response."),
  equivalentChange("beta:me.todo.lists.tasks.CreateChecklistItems", "tasks.todo.addStep", "create",
    "Same task and list preflight, displayName-only checklist creation and 201 step receipt."),
  equivalentChange("beta:me.todo.lists.tasks.DeleteChecklistItems", "tasks.todo.deleteStep", "delete",
    "Same To Do checklist path and parent checks, step If-Match parameter and empty 204 response."),
  equivalentChange("beta:planner.DeleteTasks", "tasks.planner.deleteTask", "delete",
    "Same basic task identifier and title preflight, mandatory task ETag and empty 204 response."),
  change("beta:planner.tasks.CreateMessages", "post", "beta:planner.GetTasks", "tasks.planner.postComment",
    "Verify the task title before posting one reviewed comment without mentions. Require the returned task ID and exact text."),
];
