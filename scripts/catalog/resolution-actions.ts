import { filingProof } from "./resolution-mail-filing.ts";
import { draftAction, draftProof } from "./resolution-mail-drafts.ts";
import assert from "node:assert/strict";
import { documentProof } from "./resolution-documents.ts";
import { copyProof } from "./resolution-copy.ts";
import { pageProof, titleProof } from "./resolution-content.ts";
import { excelProof } from "./resolution-excel.ts";
import { calendarProof } from "./resolution-calendar.ts";
import { meetingProof } from "./resolution-meetings.ts";
import { contactProof } from "./resolution-contacts.ts";
import { plannerProof } from "./resolution-planner.ts";
import { teamsProof } from "./resolution-teams.ts";
import type { ChangeTransport } from "./resolution.ts";

export type Lookup = { sourceId: string; scope: string; documentation: string; suffix?: string; paging?: "page" };
export type Action = { topic: string; effect: string; sourceId: string; checks: readonly Lookup[] };

const message = { sourceId: "beta:me.GetMessages", scope: "Mail.Read", documentation: "message-get" };
const folder = { sourceId: "beta:me.GetMailFolders", scope: "Mail.ReadWrite", documentation: "mailfolder-get" };
const recall = "beta:api/message-recall.md#POST /me/mailFolders/sentitems/messages/{}/recall";

// An action has a closed set of dependencies. Bind every lookup to the
// consumer, including cases where the read uses a different Graph selector.
export function actionProof(t: ChangeTransport): Action | undefined {
  const p = JSON.parse(t.preconditions);
  if (t.id.startsWith("excel.") || p.guard === "workbookComment" || p.guard === "newWorksheet") return excelProof(t);
  if (t.id.startsWith("files.")) return documentProof(t);
  if (t.id.startsWith("people.") || t.scope === "Contacts.ReadWrite") return contactProof(t);
  if (p.notesAction || t.id.startsWith("onenote.")) return pageProof(t);
  if (t.id.startsWith("sharepoint.")) return titleProof(t);
  if (p.guard === "calendar" || t.id.startsWith("calendar.")) return calendarProof(t);
  if (p.guard === "meeting" || t.id.startsWith("meetings.")) return meetingProof(t);
  if (p.guard === "teams" || t.id.startsWith("teams.")) return teamsProof(t);
  if (draftAction(t.id)) return draftProof(t);
  const filing = filingProof(t);
  if (filing) return filing;
  if (t.id === "mail.copy") return copyProof(t);
  if (t.id === "mail.rules.disable") {
    const sourceId = "v1.0:api/messagerule-update.md#PATCH /me/mailFolders/inbox/messageRules/{}";
    const lookup = "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}";
    const [get] = t.preflights;
    assert(t.version === "v1.0" && t.method === "PATCH" && t.operationId === sourceId && t.effect === "write" &&
      t.documentation === "messagerule-update" && t.scope === "MailboxSettings.ReadWrite" &&
      t.path === "/me/mailFolders/inbox/messageRules/{messageRule-id}" && p.status === 200 && p.guard === "reread" &&
      p.fixed === undefined && p.args?.additionalProperties === false && get && get.path === t.path &&
      get.operationId === lookup && get.scope === "MailboxSettings.Read", "unverified Inbox rule update");
    assert.deepEqual(p.args.properties.isEnabled, { type: "boolean", const: false });
    assert.deepEqual(p.args.required, ["ruleId", "isEnabled"]);
    assert.deepEqual(p.ids, { "messageRule-id": "ruleId" });
    assert.deepEqual(p.consumes, { ruleId: { kind: "mail.rule", from: ["mail.rules.get"] } });
    assert.deepEqual(p.fields, ["isEnabled"]);
    assert.deepEqual(JSON.parse(t.projection), { id: "id", isEnabled: "boolean" });
    assert.deepEqual(JSON.parse(get.preconditions), { args: { ruleId: "id" }, ids: p.ids, consumes: p.consumes });
    assert.deepEqual(p.ruleGuard, { isReadOnly: false, hasError: false });
    assert.deepEqual(JSON.parse(get.projection), { id: "id", displayName: "string", isEnabled: "boolean",
      isReadOnly: "boolean", hasError: "boolean" });
    return { topic: "Mail", effect: "automate future mail", sourceId,
      checks: [{ sourceId: lookup, scope: "MailboxSettings.Read", documentation: "messagerule-get" }] };
  }
  if (t.id === "tasks.todo.createList") {
    assert(t.version === "v1.0" && t.effect === "write" && t.method === "POST" && t.scope === "Tasks.ReadWrite" &&
      t.path === "/me/todo/lists" && t.operationId === "me.todo.CreateLists" && t.documentation === "todo-post-lists" &&
      p.guard === "create" && p.status === 201 && p.fixed === undefined && !t.preflights.length,
    "invalid personal list creation");
    assert.deepEqual(p.fields, ["displayName"]);
    assert.deepEqual(p.ids, {});
    assert.deepEqual(p.consumes, {});
    assert.deepEqual(JSON.parse(t.projection), { id: "id", displayName: "string" });
    return { topic: "Tasks", effect: "create", sourceId: "v1.0:me.todo.CreateLists", checks: [] };
  }
  if (t.id === "tasks.planner.createTask" || t.id === "tasks.planner.createBucket" || p.planIdFrom !== undefined) {
    const bucket = t.id === "tasks.planner.createBucket";
    const field = bucket ? "name" : "title";
    const [get] = t.preflights;
    const operation = bucket ? "planner.CreateBuckets" : "planner.CreateTasks";
    assert((bucket || t.id === "tasks.planner.createTask") && t.version === "v1.0" && t.effect === "write" &&
      t.method === "POST" && t.scope === "Tasks.ReadWrite" && t.operationId === operation &&
      t.path === (bucket ? "/planner/buckets" : "/planner/tasks") &&
      t.documentation === (bucket ? "planner-post-buckets" : "planner-post-tasks") &&
      p.guard === "reread" && p.status === 201 && p.parentField === "planId" && p.planIdFrom === "plannerPlanId" &&
      get && get.path === "/planner/plans/{plannerPlan-id}" && t.preflights.length === 1, "invalid Planner creation");
    assert.deepEqual(p.ids, { "plannerPlan-id": "plannerPlanId" });
    assert.deepEqual(p.consumes, { plannerPlanId: { kind: "tasks.planner.plan", from: ["tasks.planner.plans"] } });
    assert.deepEqual(p.fields, [field]);
    assert.deepEqual(p.fixed, bucket ? { orderHint: " !" } : undefined);
    assert.deepEqual(JSON.parse(t.projection), { id: "id", planId: "id", [field]: "string" });
    const lookup = JSON.parse(get.preconditions);
    assert.deepEqual(lookup.ids, p.ids);
    assert.deepEqual(lookup.args, { plannerPlanId: "id" });
    if (lookup.consumes !== undefined) assert.deepEqual(lookup.consumes, p.consumes);
    assert.deepEqual(JSON.parse(get.projection), { id: "id", title: "string" });
    return { topic: "Tasks", effect: bucket ? "create" : "create or assign", sourceId: "v1.0:" + operation,
      checks: [{ sourceId: "v1.0:planner.GetPlans", documentation: "plannerplan-get", scope: "Tasks.ReadWrite" }] };
  }
  if (p.plannerAction !== undefined || /^tasks\.planner\.(?:moveBucket|moveInBucket|moveInProgress|moveUnassigned|checkStep)$/.test(t.id) ||
      /^planner\.tasks\.Update(?:Bucket|Progress|AssignedTo)TaskBoardFormat$/.test(t.operationId)) return plannerProof(t);
  if (t.id === "tasks.planner.addStep" || p.checklist !== undefined || t.operationId === "planner.tasks.UpdateDetails") {
    const [task, details] = t.preflights;
    const path = "/planner/tasks/{plannerTask-id}";
    assert(t.id === "tasks.planner.addStep" && t.id === t.authority && t.target === "planner" && t.version === "v1.0" &&
      t.method === "PATCH" && t.path === path + "/details" && t.operationId === "planner.tasks.UpdateDetails" &&
      t.documentation === "plannertaskdetails-update" && t.scope === "Tasks.ReadWrite" && t.effect === "write" &&
      p.guard === "etag" && p.status === 204 && p.fixed === undefined && p.args.additionalProperties === false &&
      t.preflights.length === 2 && task?.path === path && details?.path === t.path, "unverified checklist addition");
    assert.deepEqual(p.checklist, { key: "randomUUID", "@odata.type": "microsoft.graph.plannerChecklistItem", isChecked: false });
    assert.deepEqual(p.ids, { "plannerTask-id": "plannerTaskId" });
    assert.deepEqual(p.consumes, { plannerTaskId: { kind: "tasks.planner.task", global: true,
      from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"] } });
    assert.deepEqual(p.fields, ["title"]);
    assert.deepEqual(p.args.required, ["plannerTaskId", "title"]);
    assert.deepEqual(Object.keys(p.args.properties).sort(), ["plannerTaskId", "title"]);
    assert.deepEqual(JSON.parse(t.projection), {});
    assert.deepEqual(JSON.parse(task.preconditions), { args: { plannerTaskId: "id" }, ids: p.ids, consumes: p.consumes });
    assert.deepEqual(JSON.parse(task.projection), { id: "id", title: "string" });
    assert.deepEqual(JSON.parse(details.preconditions), { ids: p.ids, skipSelect: true });
    assert.deepEqual(JSON.parse(details.projection), { id: "id", checklist: "guidKeys", "@odata.etag": "string" });
    return { topic: "Tasks", effect: "update", sourceId: "v1.0:planner.tasks.UpdateDetails", checks: [
      { sourceId: "v1.0:planner.GetTasks", documentation: "plannertask-get", scope: t.scope },
      { sourceId: "v1.0:planner.tasks.GetDetails", documentation: "plannertaskdetails-get", scope: t.scope, suffix: ".details" },
    ] };
  }
  if (t.id === "tasks.planner.postComment") {
    assert(t.version === "beta" && t.method === "POST" && t.effect === "write" && t.scope === "Tasks.ReadWrite" &&
      t.path === "/planner/tasks/{plannerTask-id}/messages" && t.documentation === "plannertask-post-messages" &&
      p.status === 201 && p.guard === "reread" && p.parentField === "parentEntityId" &&
      p.consumes?.plannerTaskId?.kind === "tasks.planner.task" && p.consumes.plannerTaskId.global === true,
    "invalid Planner comment");
    assert.deepEqual(p.fields, ["content"]);
    assert.deepEqual(JSON.parse(t.projection), { id: "id", parentEntityId: "id", mentions: [], content: "string" });
    return { topic: "Tasks", effect: "post", sourceId: "beta:planner.tasks.CreateMessages",
      checks: [{ sourceId: "beta:planner.GetTasks", documentation: "plannertask-get", scope: "Tasks.ReadWrite" }] };
  }
  if (t.id === "mail.recall" || t.id === "mail.unsubscribe") {
    assert(t.method === "POST" && t.version === "beta" && p.body === null && p.status === 202 &&
      p.consumes?.messageId?.kind === "mail.message", "invalid mail action");
    assert.deepEqual(p.consumes.messageId.from, ["mail.messages.targets"]);
    const [first, second] = t.preflights;
    assert(first && JSON.parse(first.preconditions).id === "messageId", "missing message binding");
    if (t.id === "mail.recall") {
      assert(t.path === "/me/mailFolders/sentitems/messages/{message-id}/recall" && t.documentation === "message-recall" &&
        t.effect === "write" && t.scope === "Mail.ReadWrite" && !p.ownOid && second &&
        JSON.parse(second.preconditions).id === "parentFolderId" && JSON.parse(second.projection).wellKnownName,
      "invalid recall folder binding");
      assert.deepEqual(p.requiresRights, ["mail.read"]);
      return { topic: "Mail", effect: "recall", sourceId: recall, checks: [message, { ...folder, suffix: ".folder" }] };
    }
    assert(t.path === "/users/{user-id}/messages/{message-id}/unsubscribe" && t.documentation === "message-unsubscribe" &&
      t.effect === "send" && t.scope === "Mail.Send" && p.ownOid === true, "invalid unsubscribe subject");
    assert.deepEqual(p.requiresRights, ["mail.read", "mail.send", "mail.remove"]);
    return { topic: "Mail", effect: "send and delete", sourceId: "beta:users.user.messages.message.unsubscribe", checks: [message] };
  }
}
