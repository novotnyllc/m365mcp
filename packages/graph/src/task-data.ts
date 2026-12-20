import { parseFragment, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { boardRoute, boardStatus, type Board } from "./planner-board.ts";
import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers, type Fields } from "./projection.ts";

export type TaskData = Board | "activity" | "assignments" | "requirements" | "details" | "comments" | "delta" | "planTaskDelta" | "listDelta" | "rosterDelta" | "todoDelta" | "bucketDelta" | "groupPlanDelta";
export function isTaskDelta(kind?: TaskData) {
  return kind === "rosterDelta" || kind === "planTaskDelta" || kind === "listDelta" || kind === "delta" || kind === "todoDelta" || kind === "bucketDelta" || kind === "groupPlanDelta";
}

const text = { nullable: "string" } as const;
const fields = {
  bucketOrder: { hasOrder: "boolean" },
  progressOrder: { hasOrder: "boolean" },
  assignmentOrder: { hasUnassignedOrder: "boolean", assigneeOrderCount: "number" },
  activity: { favoriteReferencesReturned: "number", lastAccessedInPastDay: ["string"] },
  assignments: {
    id: "id", assignedToMe: "boolean", assigneeCount: "number",
    assignments: [{ me: "boolean", assignedDateTime: text }],
  },
  requirements: {
    approvalRequired: { nullable: "boolean" },
    checklist: { nullable: [{ title: text, isChecked: { nullable: "boolean" }, required: { nullable: "boolean" }, lastModifiedDateTime: text }] },
    references: { nullable: [{ alias: text, type: text, lastModifiedDateTime: text }] },
  },
  details: {
    description: text,
    checklist: [{ title: "string", isChecked: "boolean" }],
    references: [{ alias: text, type: text }],
  },
  comments: { messageType: "string", createdDateTime: "string", deletedTime: text, text },
  listDelta: {
    id: "id", removed: "boolean", displayName: { optional: text },
    isShared: { optional: { nullable: "boolean" } }, isOwner: { optional: { nullable: "boolean" } },
  },
  todoDelta: {
    id: "id", removed: "boolean", title: { optional: text }, status: { optional: text },
    importance: { optional: text }, lastModifiedDateTime: { optional: text },
  },
  rosterDelta: { id: "id", removed: "boolean", title: { optional: text } },
  groupPlanDelta: { id: "id", removed: "boolean", title: { optional: text } },
  bucketDelta: { id: "id", removed: "boolean", name: { optional: text } },
  planTaskDelta: {
    id: "id", removed: "boolean", title: { optional: text },
    percentComplete: { optional: { nullable: "number" } }, dueDateTime: { optional: text },
  },
  delta: {
    id: "id", removed: "boolean", title: { optional: text },
    percentComplete: { optional: { nullable: "number" } }, dueDateTime: { optional: text },
  },
} as const satisfies Record<TaskData, Fields>;

export function taskFields(kind: TaskData): Fields {
  return structuredClone(fields[kind]);
}

// Basic Teams plans return a composite key. Unified planContainer instead
// documents a channel ID, and uses containerType rather than type.
export function taskContainerPolicy(spec: ReadSpec) {
  if (spec.op === "tasks.planner.self.rosterPlans") return "roster";
  if (spec.op === "tasks.planner.rosterPlans" || spec.op === "tasks.planner.rosterDelta" ||
      spec.path.startsWith("/planner/rosters/{plannerRoster-id}/plans")) {
    const delta = spec.op === "tasks.planner.rosterDelta";
    const issuer = spec.consumes?.rosterId;
    if (spec.method !== "GET" || spec.version !== "beta" || spec.target !== "planner" || spec.scope !== "Tasks.Read" ||
        spec.op !== (delta ? "tasks.planner.rosterDelta" : "tasks.planner.rosterPlans") ||
        spec.path !== "/planner/rosters/{plannerRoster-id}/plans" + (delta ? "/delta" : "") ||
        spec.operationId !== (delta ? "beta:api/plannerplan-delta.md#GET /planner/rosters/{}/plans/delta" : "planner.rosters.ListPlans") ||
        spec.documentation !== (delta ? "plannerplan-delta" : "plannerroster-list-plans") ||
        spec.paging !== "page" || !spec.skipTop || !!spec.skipSelect !== delta || spec.filter || spec.expandParent ||
        spec.args?.rosterId !== "id" || spec.ids?.["plannerRoster-id"] !== "rosterId" ||
        issuer?.kind !== "tasks.planner.roster" || issuer.global || issuer.parents || issuer.from.length !== 1 ||
        issuer.from[0] !== "tasks.planner.self.rosterPlans" || spec.matchArgs?.["container.containerId"] !== "rosterId" ||
        spec.taskData !== (delta ? "rosterDelta" : undefined) || spec.pagingKey !== (delta ? "$skipToken" : undefined) ||
        JSON.stringify(spec.fields) !== JSON.stringify(delta ? fields.rosterDelta : { title: "string", createdDateTime: text }) ||
        JSON.stringify(spec.produces) !== JSON.stringify(delta ? { field: "id", kind: "tasks.planner.deltaRosterPlan" } : undefined)) {
      throw new Error("Invalid roster plan authority");
    }
    return "roster";
  }
  if (spec.op === "tasks.planner.membershipPlans") return "basicGroup";
  if (spec.op === "tasks.planner.channelPlans") return "basicChannel";
  if (spec.op === "tasks.planner.unifiedChannelPlans") return "unifiedChannel";
  if (spec.op === "tasks.planner.unifiedGroupPlans") return "unifiedGroup";
}

export function checkTaskContainer(policy: NonNullable<ReturnType<typeof taskContainerPolicy>>,
  row: unknown, args: Readonly<Record<string, unknown>>) {
  if (policy === "roster") {
    if (!object(row) || !object(row.container) || row.container.type !== "roster" ||
        !rosterId(row.container.containerId)) throw new GraphError("provider_error");
    return;
  }
  const owner = policy === "basicGroup" ? args.groupId : args.teamId;
  if (!object(row) || !object(row.container) || !identifiers.guid.safeParse(owner).success) {
    throw new GraphError("provider_error");
  }
  const { containerId, type, containerType } = row.container;
  if (policy === "basicGroup") {
    if (type !== "group" || containerId !== owner) throw new GraphError("provider_error");
    return;
  }
  const group = policy === "unifiedGroup";
  if (!group && !identifiers.teamsChannelId.safeParse(args.channelId).success) throw new GraphError("provider_error");
  if (policy === "basicChannel") {
    if (type === "teamsChannel" && containerId === args.teamId + "/channels/" + args.channelId) return;
  } else if (containerType === (group ? "group" : "teamsChannel") && containerId === (group ? args.teamId : args.channelId)) {
    return;
  }
  throw new GraphError("provider_error");
}

const deltaPath = "/me/planner/tasks/delta";
const deltaUrl = "https://graph.microsoft.com/beta" + deltaPath;
const taskPath = "/planner/tasks/{plannerTask-id}";

// Planner's top-level collections are scoped by a sealed reference in the
// filter, not by a path slot. A successful page must prove that same parent
// on every row. No output from a filtered read can select a mutable resource.
const planFilter = {
  arg: "plannerPlanId", type: "id", field: "planId",
  issuer: { kind: "tasks.planner.plan", from: ["tasks.planner.plans"] },
} as const;
const teamFilter = {
  arg: "teamId", type: "guid", field: "owner",
  issuer: { kind: "teams.team", from: ["teams.joined"] },
} as const;
const taskColumns = { title: "string", percentComplete: { nullable: "number" }, dueDateTime: text } as const;
const collections = [
  ["byOwner", "/planner/plans", "planner.ListPlans", "planner-list-plans", teamFilter, { title: "string", createdDateTime: text }],
  ["bucketsByPlan", "/planner/buckets", "planner.ListBuckets", "planner-list-buckets", planFilter, { name: "string" }],
  ["tasksByPlan", "/planner/tasks", "planner.ListTasks", "planner-list-tasks", planFilter, taskColumns],
  ["unifiedByGroup", "/planner/plans_v2", "planner.ListPlans_v2", "planner-list-plans_v2",
    { ...teamFilter, field: "container/containerId" }, { displayName: "string" }],
  ["unifiedByPlan", "/planner/tasks_v2", "planner.ListTasks_v2", "planner-list-tasks_v2", {
    arg: "unifiedPlanId", type: "id", field: "planId", issuer: { kind: "tasks.planner.unifiedPlan", global: true,
      from: ["tasks.planner.unifiedGroupPlans", "tasks.planner.unifiedChannelPlans", "tasks.planner.unifiedPlans"] },
  }, { displayName: "string", status: text }],
  ["planTaskDelta", "/planner/tasks/delta", "beta:api/plannertask-delta.md#GET /planner/tasks/delta",
    "plannertask-delta", planFilter, fields.planTaskDelta],
] as const;

export function plannerQuery(spec: ReadSpec) {
  const entry = collections.find(([name, path, operation]) =>
    spec.op === "tasks.planner." + name || spec.path === path || spec.operationId === operation);
  if (!entry) return;
  const [name, path, operation, documentation, filter, columns] = entry;
  const delta = name === "planTaskDelta";
  if (spec.op !== "tasks.planner." + name || spec.path !== path || spec.operationId !== operation ||
      spec.documentation !== documentation || spec.target !== "planner" || spec.method !== "GET" ||
      spec.topic !== "tasks.planner" || spec.source !== "Planner" || spec.scope !== "Tasks.Read" ||
      spec.version !== (delta || path.endsWith("_v2") ? "beta" : "v1.0") || spec.paging !== "page" ||
      !spec.skipSelect || !spec.skipTop || spec.filter || spec.ids || spec.matchArgs || spec.expandParent || spec.binary ||
      spec.pagingKey !== (delta ? "$skipToken" : undefined) || spec.taskData !== (delta ? name : undefined) ||
      JSON.stringify(spec.fields) !== JSON.stringify(columns) ||
      JSON.stringify(spec.args) !== JSON.stringify({ [filter.arg]: filter.type }) ||
      JSON.stringify(spec.consumes) !== JSON.stringify({ [filter.arg]: filter.issuer }) ||
      JSON.stringify(spec.produces) !== JSON.stringify(delta ? { field: "id", kind: "tasks.planner.deltaPlanTask" } : undefined)) {
    throw new Error("Invalid filtered Planner collection");
  }
  return { key: filter.arg, field: filter.field, group: filter.arg === "teamId" ? "group" : undefined };
}

type Query = NonNullable<ReturnType<typeof plannerQuery>>;
export function plannerPredicate(query: Query, args: Record<string, unknown>) {
  const key = args[query.key];
  if (typeof key !== "string" || (query.key === "plannerPlanId" ?
    !/^[A-Za-z0-9_-]{28}$/.test(key) : query.key === "teamId" ? !identifiers.guid.safeParse(key).success :
    !identifiers.id.safeParse(key).success)) throw new GraphError("invalid_arguments");
  const group = query.field === "container/containerId" ? "container/containerType eq 'group' and " : "";
  return group + query.field + " eq '" + key + "'";
}

export function checkPlannerParent(query: Query, row: unknown, args: Record<string, unknown>) {
  if (query.group) {
    checkTaskContainer(query.field === "owner" ? "basicGroup" : "unifiedGroup", row, { ...args, groupId: args.teamId });
    if (query.field !== "owner") return;
  }
  if (!object(row) || row[query.field] !== args[query.key]) throw new GraphError("provider_error");
}

export function validateTaskData(spec: ReadSpec & { taskData?: TaskData }) {
  const kind = spec.taskData;
  // checkTaskSelf has already compared every field with the account-only descriptor.
  if (spec.method === "GET" && spec.taskSelf && (kind === "activity" || kind === "listDelta" || kind === "todoDelta")) return;
  if (kind === "rosterDelta" && taskContainerPolicy(spec) === "roster" && spec.op === "tasks.planner.rosterDelta") return;
  if (kind === "planTaskDelta" && plannerQuery(spec)) return;
  if (kind === "listDelta") {
    if (spec.method === "GET" && spec.skipSelect && spec.skipTop && !spec.filter &&
        spec.scope === "Tasks.ReadWrite" && spec.source === "To Do" && spec.topic === "tasks.todo" &&
        spec.op === "tasks.todo.listDelta" && spec.version === "v1.0" && spec.target === "me" &&
        spec.path === "/me/todo/lists/delta" && spec.documentation === "todotasklist-delta" &&
        spec.operationId === "v1.0:api/todotasklist-delta.md#GET /me/todo/lists/delta" &&
        !spec.args && !spec.ids && !spec.matchArgs && !spec.consumes && spec.produces?.field === "id" &&
        spec.produces.kind === "tasks.todo.deltaList" && spec.paging === "page" && spec.pagingKey === "$skiptoken" &&
        JSON.stringify(spec.fields) === JSON.stringify(fields.listDelta)) return;
    throw new Error("Invalid To Do list delta contract");
  }
  if (spec.method === "GET" && spec.skipSelect && !spec.filter && spec.scope === "Tasks.Read" &&
      (kind === "todoDelta" || kind === "bucketDelta") && spec.paging === "page" && spec.skipTop &&
      JSON.stringify(spec.fields) === JSON.stringify(fields[kind]) && spec.produces?.field === "id") {
    const todo = kind === "todoDelta";
    const key = todo ? "todoListId" : "plannerPlanId";
    const parent = spec.consumes?.[key];
    if (parent && !parent.global && parent.from.length === 1 && spec.args?.[key] === "id") {
      if (todo && spec.op === "tasks.todo.taskDelta" && spec.version === "v1.0" && spec.source === "To Do" &&
          spec.target === "me" && spec.path === "/me/todo/lists/{todoTaskList-id}/tasks/delta" &&
          spec.operationId === "v1.0:api/todotask-delta.md#GET /me/todo/lists/{}/tasks/delta" &&
          spec.documentation === "todotask-delta" && spec.ids?.["todoTaskList-id"] === key &&
          parent.kind === "tasks.todo.list" && parent.from[0] === "tasks.todo.lists" && !spec.matchArgs &&
          spec.produces.kind === "tasks.todo.deltaTask" && spec.pagingKey === "$skiptoken") return;
      if (!todo && spec.op === "tasks.planner.bucketDelta" && spec.version === "beta" && spec.source === "Planner" &&
          spec.target === "planner" && spec.path === "/planner/plans/{plannerPlan-id}/buckets/delta" &&
          spec.operationId === "beta:api/plannerbucket-delta.md#GET /planner/plans/{}/buckets/delta" &&
          spec.documentation === "plannerbucket-delta" && spec.ids?.["plannerPlan-id"] === key &&
          parent.kind === "tasks.planner.plan" && parent.from[0] === "tasks.planner.plans" &&
          spec.matchArgs?.planId === key && spec.produces.kind === "tasks.planner.deltaBucket" &&
          spec.pagingKey === "$skipToken") return;
    }
    throw new Error("Invalid task change feed");
  }
  if (spec.method === "GET" && spec.skipSelect && !spec.filter && spec.scope === "Tasks.Read" &&
      spec.source === "Planner" && kind && Object.hasOwn(fields, kind) &&
      JSON.stringify(spec.fields) === JSON.stringify(fields[kind])) {
    if (kind === "activity") {
      if (spec.op === "tasks.planner.personalActivity" && spec.version === "beta" && spec.target === "me" &&
          spec.path === "/me/planner" && spec.documentation === "planneruser-get" && spec.operationId === "me.GetPlanner" &&
          !spec.args && !spec.ids && !spec.matchArgs && !spec.consumes && !spec.produces && spec.paging === "single") return;
    } else if (kind === "groupPlanDelta") {
      const parent = spec.consumes?.teamId;
      if (spec.op === "tasks.planner.groupPlanDelta" && spec.version === "beta" && spec.target === "groups" &&
          spec.path === "/groups/{group-id}/planner/plans/delta" && spec.documentation === "plannerplan-delta" &&
          spec.operationId === "beta:api/plannerplan-delta.md#GET /groups/{}/planner/plans/delta" &&
          spec.args?.teamId === "guid" && spec.ids?.["group-id"] === "teamId" && parent?.kind === "teams.team" &&
          !parent.global && !parent.parents?.length && parent.from.length === 1 && parent.from[0] === "teams.joined" &&
          spec.matchArgs?.["container.containerId"] === "teamId" && spec.produces?.field === "id" &&
          spec.produces.kind === "tasks.planner.deltaGroupPlan" && spec.paging === "page" &&
          spec.skipTop && spec.pagingKey === "$skipToken") return;
    } else if (kind === "delta") {
      if (spec.op === "tasks.planner.assignedDelta" && spec.version === "beta" && spec.target === "me" &&
          spec.path === deltaPath && spec.documentation === "plannertask-delta" &&
          spec.operationId === "beta:api/plannertask-delta.md#GET " + deltaPath &&
          !spec.args && !spec.ids && !spec.matchArgs && !spec.consumes && spec.produces?.field === "id" &&
          spec.produces.kind === "tasks.planner.deltaTask" && spec.paging === "page" &&
          spec.skipTop && spec.pagingKey === "$skipToken") return;
    } else if (spec.target === "planner" && spec.ids?.["plannerTask-id"] === "plannerTaskId" &&
        spec.consumes?.plannerTaskId?.kind === "tasks.planner.task" && spec.consumes.plannerTaskId.global &&
        !spec.produces) {
      if (kind === "bucketOrder" || kind === "progressOrder" || kind === "assignmentOrder") {
        const route = boardRoute(kind);
        if (spec.version === "v1.0" && spec.topic === "tasks.planner" && spec.op === "tasks.planner." + kind &&
            spec.operationId === route.get && spec.path === route.path && spec.documentation === route.document + "-get" &&
            spec.paging === "single" && !spec.skipTop && !spec.pagingKey && !spec.expandParent &&
            spec.matchArgs?.id === "plannerTaskId" && Object.keys(spec.matchArgs).length === 1 &&
            spec.args?.plannerTaskId === "id" && Object.keys(spec.args).length === 1 &&
            !spec.consumes.plannerTaskId.parents && JSON.stringify(spec.consumes.plannerTaskId.from) === JSON.stringify([
              "tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks",
            ])) return;
      }
      if (kind === "assignments" && spec.op === "tasks.planner.assignments" && spec.version === "beta" &&
          spec.operationId === "planner.GetTasks" && spec.documentation === "plannertask-get" &&
          spec.path === taskPath && spec.matchArgs?.id === "plannerTaskId" && spec.paging === "single") return;
      if (kind === "requirements" && spec.op === "tasks.planner.requirements" && spec.version === "beta" &&
          spec.topic === "tasks.planner" && spec.operationId === "planner.tasks.GetDetails" &&
          spec.documentation === "plannertaskdetails-get" && spec.path === taskPath + "/details" &&
          spec.matchArgs?.id === "plannerTaskId" && Object.keys(spec.matchArgs).length === 1 &&
          spec.paging === "single" && !spec.skipTop && !spec.pagingKey &&
          spec.args?.plannerTaskId === "id" && Object.keys(spec.args).length === 1 &&
          !spec.consumes.plannerTaskId.parents && JSON.stringify(spec.consumes.plannerTaskId.from) === JSON.stringify([
            "tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks",
          ])) return;
      if (kind === "details" && spec.op === "tasks.planner.details" && spec.version === "v1.0" &&
          spec.operationId === "planner.tasks.GetDetails" && spec.documentation === "plannertaskdetails-get" &&
          spec.path === taskPath + "/details" && spec.matchArgs?.id === "plannerTaskId" && spec.paging === "single") return;
      if (kind === "comments" && spec.op === "tasks.planner.comments" && spec.version === "beta" &&
          spec.operationId === "planner.tasks.ListMessages" && spec.documentation === "plannertask-list-messages" &&
          spec.path === taskPath + "/messages" && spec.matchArgs?.parentEntityId === "plannerTaskId" &&
          spec.paging === "page" && spec.skipTop && spec.pagingKey === "$skipToken") return;
    }
  }
  throw new Error("Invalid Planner data contract");
}

// The rosterPlans and delta examples use GUIDs and 28-character Planner keys respectively.
function rosterId(value: unknown) {
  return typeof value === "string" && (/^[a-zA-Z0-9_-]{28}$/.test(value) || identifiers.guid.safeParse(value).success);
}

// Match raw bytes before URL normalization. Bucket and group examples use
// different OData key syntax. Derive each from its original sealed selector.
export function taskDeltaLink(value: unknown, first: URL, code: "invalid_cursor" | "provider_error"): string {
  if (typeof value !== "string" || value.length > 8192 ||
      first.origin !== "https://graph.microsoft.com") throw new GraphError(code);
  const index = value.indexOf("?");
  const url = value.slice(0, index);
  const query = value.slice(index + 1);
  const selected = /^https:\/\/graph\.microsoft\.com\/beta\/planner\/tasks\/delta\?%24filter=planId%20eq%20%27([a-zA-Z0-9_-]{28})%27$/.exec(first.href)?.[1];
  if (selected && url === first.origin + "/beta/planner/plans('" + selected + "')/tasks" &&
      /^(?:(?:%24|\$)expand=details&)?(?:%24|\$)delta[Tt]oken=[a-zA-Z0-9._~-]+(?:%257[eE][a-zA-Z0-9._~-]+)?$/.test(query)) return value;
  if (first.href !== first.origin + first.pathname) throw new GraphError(code);
  // The examples put a skip token in a delta link. Only accept the documented
  // end-of-round token here. A skip token belongs to a next link.
  const user = /^\/v1\.0\/users\/([^/]+)\/todo\//.exec(first.pathname)?.[1];
  const todoPath = user && identifiers.guid.safeParse(user).success ?
    first.pathname.replace("/users/" + user + "/", "/me/") : first.pathname;
  if (todoPath === "/v1.0/me/todo/lists/delta" && url === first.href &&
      /^(?:%24|\$)deltatoken=[a-zA-Z0-9_-]+={0,2}$/.test(query)) return value;
  if (first.href === deltaUrl && url === deltaUrl &&
      /^(?:(?:%24|\$)expand=details&)?(?:%24|\$)delta[Tt]oken=[a-zA-Z0-9._~-]+(?:%257[eE][a-zA-Z0-9._~-]+)?$/
        .test(query)) return value;
  const roster = /^\/beta\/planner\/rosters\/([^/]+)\/plans\/delta$/.exec(first.pathname)?.[1];
  if (rosterId(roster) && url === first.origin + "/beta/planner/rosters/('" + roster + "')/plans" &&
      /^deltatoken=[a-zA-Z0-9._~-]+(?:%257[eE][a-zA-Z0-9._~-]+)?$/.test(query)) return value;
  const group = /^\/beta\/groups\/([^/]+)\/planner\/plans\/delta$/.exec(first.pathname)?.[1];
  if (group && identifiers.guid.safeParse(group).success &&
      url === first.origin + "/beta/groups/('" + group + "')/planner/plans" &&
      /^deltatoken=[a-zA-Z0-9._~-]+(?:%257[eE][a-zA-Z0-9._~-]+)?$/.test(query)) return value;
  const plan = /^\/beta\/planner\/plans\/([a-zA-Z0-9_-]{1,512})\/buckets\/delta$/.exec(first.pathname)?.[1];
  if (plan && (url === first.origin + "/beta/planner/plans('" + plan + "')/buckets" &&
      /^deltatoken=[a-zA-Z0-9._~-]+(?:%257[eE][a-zA-Z0-9._~-]+)?$/.test(query) ||
      url === first.href && /^(?:%24|\$)deltaToken=[a-zA-Z0-9._~-]+$/.test(query))) return value;
  if (/^\/v1\.0\/me\/todo\/lists\/[a-zA-Z0-9_-]{1,512}(?:%3D){0,2}\/tasks\/delta$/.test(todoPath) &&
      (url === first.href || url === first.href.replaceAll("%3D", "=")) &&
      /^(?:%24|\$)deltatoken=[a-zA-Z0-9_-]+={0,2}$/.test(query)) return value;
  throw new GraphError(code);
}

function plain(value: unknown) {
  if (typeof value !== "string" || !value.isWellFormed()) throw new GraphError("provider_error");
  if (value.length > 4096) throw new GraphError("too_large");
  // Never promote a URL or markup to display text via an alias or decoded entity.
  return /[<>]|(?:[a-z][\w+.-]*:|%3a)?(?:\/\/|%2f%2f)|\b(?:www\.|mailto:|data:|javascript:)|[\p{Cf}\p{Cc}]/iu
    .test(value.replace(/[\n\r\t]/g, "")) ? null : value;
}

function comment(value: unknown) {
  if (typeof value !== "string" || !value.isWellFormed()) throw new GraphError("provider_error");
  if (value.length > 8192) throw new GraphError("too_large");
  let text = "";
  const queue: Tree.Node[] = [parseFragment(value)];
  for (let node = queue.pop(); node; node = queue.pop()) {
    if ("value" in node) text += node.value;
    if ("tagName" in node) {
      if (!/^(div|p|br|b|strong|i|em|u|span|ul|ol|li|a)$/.test(node.tagName) ||
          node.attrs.some(a => node.tagName !== "a" || a.name !== "href")) return null;
      if (/^(div|p|br|li)$/.test(node.tagName)) text += "\n";
    }
    if ("childNodes" in node) queue.push(...node.childNodes.slice().reverse());
  }
  return plain(text.trim());
}

function entries(value: unknown) {
  if (!object(value)) throw new GraphError("provider_error");
  const entries = Object.entries(value);
  if (entries.length > 100) throw new GraphError("too_large");
  return entries;
}

// These app-maintained maps can contain obsolete titles and IDs. Neither is
// evidence of current access. Count only returned references and never join
// an access time to a plan or infer an authoritative activity log.
const accessTime = z.iso.datetime();
function activity(data: Record<string, unknown>, oid?: string) {
  if (!oid || !identifiers.guid.safeParse(oid).success) throw new GraphError("unavailable");
  // planneruser-get illustrates a value wrapper around a single object.
  const user = Object.hasOwn(data, "value") ? data.value : data;
  if (!object(user) || typeof user.id !== "string" || user.id.toLowerCase() !== oid.toLowerCase() ||
      user !== data && ("id" in data || "favoritePlanReferences" in data || "recentPlanReferences" in data) ||
      Object.keys(user).some(key => key.endsWith("@odata.nextLink") || key.endsWith("@odata.deltaLink"))) {
    throw new GraphError("provider_error");
  }
  function references(value: unknown) {
    const rows = entries(value).filter(([key]) => key !== "@odata.type");
    return rows.map(([key, record]) => {
      if (!/^[a-zA-Z0-9_-]{28}$/.test(key) || !object(record)) throw new GraphError("provider_error");
      return record;
    });
  }
  const favorites = references(user.favoritePlanReferences);
  const now = Date.now();
  const recent = references(user.recentPlanReferences).flatMap(record => {
    const at = record.lastAccessedDateTime;
    if (at === null) return [];
    if (typeof at !== "string" || at.length > 28 || !accessTime.safeParse(at).success) throw new GraphError("provider_error");
    const time = Date.parse(at);
    if (!Number.isFinite(time) || time > now) throw new GraphError("provider_error");
    return now - time <= 86_400_000 ? [new Date(time).toISOString()] : [];
  });
  return { favoriteReferencesReturned: favorites.length, lastAccessedInPastDay: recent.sort().reverse() };
}

export function taskLabel(value: unknown) {
  if (value == null) return null;
  const label = plain(value);
  if (!label) return null;
  const normalized = label.normalize("NFKC");
  return /[^\p{L}\p{M}\p{N}\p{Zs}.,!?'"‘’“”()\-–—]|[\p{L}\p{N}]\.[\p{L}\p{N}]/u.test(normalized) ? null : label;
}

function modified(value: unknown) {
  if (value == null) return null;
  if (!accessTime.safeParse(value).success) throw new GraphError("provider_error");
  return value;
}

function requirements(row: Record<string, unknown>) {
  const data = row.completionRequirements;
  if (data != null && !object(data)) throw new GraphError("provider_error");
  const approval = data?.approvalRequirement;
  const steps = data?.checklistRequirement;
  if (approval != null && !object(approval) || steps != null && !object(steps)) throw new GraphError("provider_error");
  const ids = steps?.requiredChecklistItemIds;
  if (ids != null && !Array.isArray(ids)) throw new GraphError("provider_error");
  if (ids && ids.length > 100) throw new GraphError("too_large");
  const required = new Set<string>();
  for (const id of ids ?? []) {
    if (!identifiers.guid.safeParse(id).success || required.has(id.toLowerCase())) throw new GraphError("provider_error");
    required.add(id.toLowerCase());
  }
  // Missing requirement data says nothing about whether a step is optional.
  const seen = new Set<string>();
  const checklist = row.checklist == null ? null : entries(row.checklist).map(([key, step]) => {
    const id = key.toLowerCase();
    if (!identifiers.guid.safeParse(id).success || seen.has(id) || !object(step)) throw new GraphError("provider_error");
    seen.add(id);
    return { title: taskLabel(step.title), isChecked: step.isChecked ?? null,
      required: ids == null ? null : required.has(id), lastModifiedDateTime: modified(step.lastModifiedDateTime) };
  });
  for (const id of required) if (!seen.has(id)) throw new GraphError("provider_error");
  const references = row.references == null ? null : entries(row.references).map(([key, ref]) => {
    if (!/^https?(?:%3a|:)\/\/[^\s]+$/i.test(key) || !object(ref)) throw new GraphError("provider_error");
    return { alias: taskLabel(ref.alias), type: taskLabel(ref.type), lastModifiedDateTime: modified(ref.lastModifiedDateTime) };
  });
  return { approvalRequired: approval?.isApprovalRequired ?? null, checklist, references };
}

export function taskRow(kind: TaskData, row: unknown, oid?: string): unknown {
  if (!object(row)) throw new GraphError("provider_error");
  if (kind === "bucketOrder" || kind === "progressOrder" || kind === "assignmentOrder") return boardStatus(kind, row);
  if (kind === "activity") return activity(row, oid);
  if (kind === "requirements") return requirements(row);
  if (kind === "assignments") {
    if (!oid || !identifiers.guid.safeParse(oid).success) throw new GraphError("unavailable");
    const seen = new Set<string>();
    const assignments = entries(row.assignments).map(([key, assignment]) => {
      const user = key.toLowerCase();
      if (!identifiers.guid.safeParse(user).success || seen.has(user) || !object(assignment)) throw new GraphError("provider_error");
      seen.add(user);
      const at = assignment.assignedDateTime;
      if (at != null && (typeof at !== "string" || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,9})?Z$/.test(at) ||
          !Number.isFinite(Date.parse(at)))) throw new GraphError("provider_error");
      return { me: user === oid.toLowerCase(), assignedDateTime: at ?? null };
    });
    return { id: row.id, assignedToMe: seen.has(oid.toLowerCase()), assigneeCount: seen.size, assignments };
  }
  if (kind === "details") {
    return {
      description: row.description == null ? null : plain(row.description),
      checklist: entries(row.checklist).map(([key, step]) => {
        if (!/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/i.test(key) || !object(step)) throw new GraphError("provider_error");
        return { title: plain(step.title), isChecked: step.isChecked };
      }),
      references: entries(row.references).map(([key, ref]) => {
        if (!/^https?(?:%3a|:)\/\/[^\s]+$/i.test(key) || !object(ref)) throw new GraphError("provider_error");
        return { alias: ref.alias == null ? null : plain(ref.alias), type: ref.type == null ? null : plain(ref.type) };
      }),
    };
  }
  if (kind === "comments") {
    // The beta list example uses deletedTime and the schema uses deletedDateTime.
    // Require explicit evidence that the message is live before displaying text.
    const { messageType, createdDateTime } = row;
    const deletedTime = row.deletedTime ?? row.deletedDateTime ?? null;
    const live = deletedTime === null && (row.deletedTime === null || row.deletedDateTime === null);
    return { messageType, createdDateTime, deletedTime,
      text: live && messageType === "richTextHtml" && row.content != null ? comment(row.content) : null };
  }
  // A tombstone still needs the same group evidence as a live plan.
  // matchArgs checks containerId first. Never advance past an unbound removal.
  if (kind === "groupPlanDelta" && (!object(row.container) || row.container.type !== "group")) {
    throw new GraphError("provider_error");
  }
  const removed = row["@removed"];
  if (removed !== undefined) {
    if (!object(removed) || (removed.reason !== "deleted" && removed.reason !== "changed")) throw new GraphError("provider_error");
    return { id: row.id, removed: true };
  }
  if (kind === "rosterDelta" || kind === "groupPlanDelta") return { id: row.id, removed: false, title: row.title };
  if (kind === "bucketDelta") return { id: row.id, removed: false, name: row.name };
  if (kind === "listDelta") {
    const { id, displayName, isShared, isOwner } = row;
    return { id, removed: false, displayName, isShared, isOwner };
  }
  if (kind === "todoDelta") {
    const { id, title, status, importance, lastModifiedDateTime } = row;
    return { id, title, status, importance, lastModifiedDateTime, removed: false };
  }
  const { id, title, percentComplete, dueDateTime } = row;
  return { id, title, percentComplete, dueDateTime, removed: false };
}
