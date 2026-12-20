import { defineRead, type ReadContract } from "../contracts.ts";
import { taskSelfSpecs } from "../task-self.ts";
import { taskFields } from "../task-data.ts";

const read = { revision: "1", method: "GET", effect: "read", scope: "Tasks.Read", paging: "page" } as const;
const todo = { ...read, version: "v1.0", source: "To Do", topic: "tasks.todo", target: "me" } as const;
const planner = { ...read, version: "v1.0", source: "Planner", topic: "tasks.planner", target: "planner" } as const;
const mine = { ...planner, target: "me" } as const;
const noQuery = { skipSelect: true, skipTop: true } as const;

const text = { nullable: "string" } as const;
const nullableNumber = { nullable: "number" } as const;
const date = { nullable: { dateTime: "string", timeZone: text } } as const;
const todoList = { id: "id", displayName: text, isOwner: "boolean", isShared: "boolean", wellknownListName: "string" } as const;
const todoTask = { id: "id", title: text, status: "string", importance: "string", dueDateTime: date } as const;
const step = { id: "id", displayName: text, isChecked: { nullable: "boolean" } } as const;
const reference = { id: "id", displayName: text, applicationName: text } as const;
const attachment = { id: "id", name: text, size: "number", contentType: text } as const;
const planSummary = { title: "string", createdDateTime: text } as const;
const plan = { id: "id", ...planSummary } as const;
const categoryDescriptions = Object.fromEntries(
  Array.from({ length: 25 }, (_, i) => ["category" + (i + 1), { optional: text }] as const));
const snapshot = { optional: { nullable: {
  title: { optional: text }, percentComplete: { optional: nullableNumber }, priority: { optional: nullableNumber },
  startDateTime: { optional: text }, dueDateTime: { optional: text }, completedDateTime: { optional: text },
} } } as const;
const actorName = { optional: { nullable: { displayName: { optional: text } } } } as const;
const goal = { id: "id", displayName: "string", status: "string", priority: nullableNumber, startDate: text, finishDate: text } as const;
const task = { id: "id", title: "string", percentComplete: nullableNumber, dueDateTime: text } as const;

const listRef = { kind: "tasks.todo.list", from: ["tasks.todo.lists"] } as const;
const inList = {
  args: { todoListId: "id" }, ids: { "todoTaskList-id": "todoListId" },
  consumes: { todoListId: listRef }, example: { todoListId: "listA=" },
} as const;
const inTodoTask = {
  args: { ...inList.args, todoTaskId: "id" }, ids: { ...inList.ids, "todoTask-id": "todoTaskId" },
  consumes: {
    todoListId: listRef,
    todoTaskId: { kind: "tasks.todo.task", from: ["tasks.todo.tasks"], parents: ["todoListId"] },
  },
  example: { ...inList.example, todoTaskId: "taskA=" },
} as const;
const todoTaskPath = "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}";
function todoChild(key: string, slot: string, kind: string, from: string) {
  return {
    args: { ...inTodoTask.args, [key]: "id" },
    ids: { ...inTodoTask.ids, [slot]: key },
    consumes: { ...inTodoTask.consumes, [key]: { kind, from: [from], parents: ["todoListId", "todoTaskId"] } },
    example: { ...inTodoTask.example, [key]: "childA" },
  } as const;
}
const inPlan = {
  args: { plannerPlanId: "id" }, ids: { "plannerPlan-id": "plannerPlanId" },
  consumes: { plannerPlanId: { kind: "tasks.planner.plan", from: ["tasks.planner.plans"] } },
  matchArgs: { planId: "plannerPlanId" },
  example: { plannerPlanId: "Plan012345678901234567890123" },
} as const;
const inPlannerTask = {
  args: { plannerTaskId: "id" }, ids: { "plannerTask-id": "plannerTaskId" },
  consumes: { plannerTaskId: {
    kind: "tasks.planner.task", global: true,
    from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"],
  } },
  example: { plannerTaskId: "Task012345678901234567890123" },
} as const;
const inBucket = {
  args: { plannerBucketId: "id" }, ids: { "plannerBucket-id": "plannerBucketId" },
  consumes: { plannerBucketId: { kind: "tasks.planner.bucket", from: ["tasks.planner.buckets"], global: true } },
  example: { plannerBucketId: "Bucket0123456789012345678901" },
} as const;
// The team resource documents that its ID is also its backing group's ID.
// Only joined teams qualify. Channel references must belong to that same team.
const joinedGroup = {
  target: "groups", args: { teamId: "guid" }, ids: { "group-id": "teamId" },
  consumes: { teamId: { kind: "teams.team", from: ["teams.joined"] } },
  example: { teamId: "00000000-0000-4000-8000-000000000001" },
} as const;
const joinedChannel = {
  target: "teams", args: { ...joinedGroup.args, channelId: "teamsChannelId" },
  ids: { "team-id": "teamId", "channel-id": "channelId" },
  consumes: {
    ...joinedGroup.consumes,
    channelId: { kind: "teams.channel", from: ["teams.channels", "teams.primaryChannel"], parents: ["teamId"] },
  },
  example: { ...joinedGroup.example, channelId: "19:example@thread.tacv2" },
} as const;
// Unified entities have their own global GET routes and unique IDs. Keep their
// issuer sets disjoint from basic Planner and all change preflights.
const unified = { ...planner, version: "beta" } as const;
const unifiedPlan = { id: "id", displayName: "string" } as const;
const unifiedTask = { ...unifiedPlan, status: text } as const;
const unifiedPlanRef = { field: "id", kind: "tasks.planner.unifiedPlan" } as const;
const unifiedTaskRef = { field: "id", kind: "tasks.planner.unifiedTask" } as const;
const inUnifiedPlan = {
  args: { unifiedPlanId: "id" }, ids: { "plan-id": "unifiedPlanId" },
  consumes: { unifiedPlanId: {
    kind: unifiedPlanRef.kind, global: true,
    from: ["tasks.planner.unifiedGroupPlans", "tasks.planner.unifiedChannelPlans", "tasks.planner.unifiedPlans"],
  } },
  example: { unifiedPlanId: "00000000-0000-4000-8000-000000000002" },
} as const;
export const bindings = { inList, inTodoTask, inPlan, inPlannerTask, inBucket };
const taskReference = { field: "id", kind: "tasks.planner.task" } as const;

// Evidence only. Activity history needs its own explicit local consent.
export const personalActivity = defineRead({
  ...mine, version: "beta", op: "tasks.planner.personalActivity", paging: "single", skipSelect: true,
  operationId: "me.GetPlanner", documentation: "planneruser-get", path: "/me/planner",
  fields: taskFields("activity"), taskData: "activity",
  label: { en: "Check my Planner activity history", es: "Ver mi historial de actividad en Planner", ja: "自分の Planner アクティビティ履歴を確認" },
  description: "Count returned favorite references and show last access times reported by apps in the past 24 hours. History can be incomplete.",
  terms: "Planner history recent access favorites historial acceso favoritos 履歴 最近のアクセス お気に入り", example: {},
});

export const membershipPlans = defineRead({
  ...planner, version: "beta", target: "groups", groupMail: true, op: "tasks.planner.membershipPlans",
  operationId: "groups.planner.ListPlans", documentation: "plannergroup-list-plans",
  path: "/groups/{group-id}/planner/plans", args: { groupId: "guid" }, ids: { "group-id": "groupId" },
  consumes: { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } },
  fields: planSummary, matchArgs: { "container.containerId": "groupId" },
  label: { en: "List plans for a group I belong to", es: "Ver planes de un grupo al que pertenezco", ja: "所属グループのプラン一覧" },
  description: "Read basic plan titles and creation dates for a Microsoft 365 group after checking direct membership.",
  terms: "Planner group membership plans planes grupo pertenencia グループ メンバー プラン",
  example: { groupId: "00000000-0000-4000-8000-000000000001" },
});

export const plannerRequirements = defineRead({
  ...planner, ...inPlannerTask, version: "beta", op: "tasks.planner.requirements", paging: "single", skipSelect: true,
  operationId: "planner.tasks.GetDetails", documentation: "plannertaskdetails-get",
  path: "/planner/tasks/{plannerTask-id}/details", taskData: "requirements",
  matchArgs: { id: "plannerTaskId" }, fields: taskFields("requirements"),
  label: { en: "Check Planner task requirements", es: "Ver requisitos de una tarea de Planner", ja: "Planner タスクの完了条件を確認" },
  description: "Read reported approval and checklist requirements, check marks, reference labels and modification times. Other requirements may apply.",
  terms: "required checklist approval references completion requisitos aprobación lista de comprobación 必須 チェックリスト 承認 参照",
});

export const attachmentText = defineRead({
  ...todo, ...todoChild("attachmentId", "attachmentBase-id", "tasks.todo.attachment", "tasks.todo.attachments"),
  op: "tasks.todo.attachmentText", operationId: "me.todo.lists.tasks.GetAttachmentsContent",
  documentation: "taskfileattachment-get", path: todoTaskPath + "/attachments/{attachmentBase-id}/$value",
  paging: "single", binary: "todoText", fields: { text: "string" },
  label: { en: "Read To Do attachment text", es: "Leer el texto de un adjunto de To Do", ja: "To Do の添付テキストを読む" },
  description: "Read one To Do attachment as untrusted UTF-8 plain text up to 4 KiB. Links and markup are rejected.",
  terms: "attachment plain text content adjunto texto sin formato 添付ファイル プレーンテキスト",
});

const filtered = { ...planner, ...noQuery } as const;
const teamFilter = { args: joinedGroup.args, consumes: joinedGroup.consumes, example: joinedGroup.example };
const planFilter = { args: inPlan.args, consumes: inPlan.consumes, example: inPlan.example };

const inRoster = {
  args: { rosterId: "id" }, ids: { "plannerRoster-id": "rosterId" },
  consumes: { rosterId: { kind: "tasks.planner.roster", from: ["tasks.planner.self.rosterPlans"] } },
  matchArgs: { "container.containerId": "rosterId" }, example: { rosterId: "00000000-0000-4000-8000-000000000001" },
} as const;

export const heldTaskReads: readonly ReadContract[] = [
  defineRead({
    ...planner, version: "beta", ...inRoster, op: "tasks.planner.rosterPlans", operationId: "planner.rosters.ListPlans",
    path: "/planner/rosters/{plannerRoster-id}/plans", documentation: "plannerroster-list-plans",
    fields: planSummary, skipTop: true,
    label: { en: "List plans in a roster", es: "Ver planes de una lista de miembros", ja: "名簿に含まれるプラン一覧" },
    description: "Read titles and creation times in one roster selected from your account. Member identities stay hidden.",
    terms: "roster plans lista de miembros planes 名簿 プラン",
  }),
  defineRead({
    ...planner, version: "beta", ...inRoster, ...noQuery, op: "tasks.planner.rosterDelta", documentation: "plannerplan-delta",
    operationId: "beta:api/plannerplan-delta.md#GET /planner/rosters/{}/plans/delta",
    path: "/planner/rosters/{plannerRoster-id}/plans/delta", pagingKey: "$skipToken",
    fields: taskFields("rosterDelta"), taskData: "rosterDelta", produces: { field: "id", kind: "tasks.planner.deltaRosterPlan" },
    label: { en: "Track roster plan changes", es: "Ver cambios en planes de una lista de miembros", ja: "名簿内のプランの変更" },
    description: "Read plan changes in your selected roster. Each change must identify that roster. IDs are temporary.",
    terms: "roster plan changes delta cambios planes 名簿 プラン 変更",
  }),
  ...taskSelfSpecs().map(defineRead),
  defineRead({
    ...filtered, ...teamFilter, op: "tasks.planner.byOwner", operationId: "planner.ListPlans",
    path: "/planner/plans", documentation: "planner-list-plans", fields: planSummary,
    label: { en: "Check plans owned by a team I joined", es: "Ver planes de un equipo del que soy miembro", ja: "参加しているチームが所有するプランを確認" },
    description: "Read basic plan names and creation times for a joined team. Verify both owner and container.",
    terms: "plans team owner planes equipo propietario プラン 所有者 チーム",
  }),
  defineRead({
    ...filtered, ...planFilter, op: "tasks.planner.bucketsByPlan", operationId: "planner.ListBuckets",
    path: "/planner/buckets", documentation: "planner-list-buckets", fields: { name: "string" },
    label: { en: "Check buckets by plan", es: "Consultar depósitos por plan", ja: "プラン別にバケットを確認" },
    description: "Read the names of buckets filtered to a selected basic plan.",
    terms: "bucket names plan depósitos plan バケット プラン",
  }),
  defineRead({
    ...filtered, ...planFilter, op: "tasks.planner.tasksByPlan", operationId: "planner.ListTasks",
    path: "/planner/tasks", documentation: "planner-list-tasks",
    fields: { title: "string", percentComplete: nullableNumber, dueDateTime: text },
    label: { en: "Check tasks by plan", es: "Consultar tareas por plan", ja: "プラン別にタスクを確認" },
    description: "Read task titles, progress and deadlines filtered to the selected basic plan, including other people's tasks.",
    terms: "shared plan tasks progress tareas plan compartido 共有プラン タスク",
  }),
  defineRead({
    ...filtered, ...teamFilter, version: "beta", op: "tasks.planner.unifiedByGroup", operationId: "planner.ListPlans_v2",
    path: "/planner/plans_v2", documentation: "planner-list-plans_v2", fields: { displayName: "string" },
    label: { en: "Check Unified plans by group", es: "Ver planes unificados por grupo", ja: "グループ別に統合プランを確認" },
    description: "Read Unified plan names for the group behind a joined team.",
    terms: "Unified planner plans group planes unificados grupo グループ 統合プラン",
  }),
  defineRead({
    ...filtered, version: "beta", op: "tasks.planner.unifiedByPlan", operationId: "planner.ListTasks_v2",
    args: inUnifiedPlan.args, consumes: inUnifiedPlan.consumes, example: inUnifiedPlan.example,
    path: "/planner/tasks_v2", documentation: "planner-list-tasks_v2", fields: { displayName: "string", status: text },
    label: { en: "Check Unified tasks by plan", es: "Ver tareas unificadas por plan", ja: "プラン別に統合タスクを確認" },
    description: "Read task names and status filtered to the selected Unified plan, including other people's tasks.",
    terms: "Unified planner tasks status tareas unificadas estado 統合タスク 状態",
  }),
  defineRead({
    ...filtered, ...planFilter, version: "beta", op: "tasks.planner.planTaskDelta", documentation: "plannertask-delta",
    operationId: "beta:api/plannertask-delta.md#GET /planner/tasks/delta", path: "/planner/tasks/delta", pagingKey: "$skipToken",
    fields: taskFields("planTaskDelta"), taskData: "planTaskDelta", produces: { field: "id", kind: "tasks.planner.deltaPlanTask" },
    label: { en: "Check changes to plan tasks", es: "Ver cambios en tareas del plan", ja: "プランのタスク変更を確認" },
    description: "Read changes to tasks in one shared basic plan. Each change must identify that plan. IDs are temporary.",
    terms: "delta shared plan task changes tareas cambios plan compartido 共有プラン タスク 変更 差分",
  }),
  defineRead({
    ...todo, ...noQuery, op: "tasks.todo.listDelta", scope: "Tasks.ReadWrite", documentation: "todotasklist-delta",
    operationId: "v1.0:api/todotasklist-delta.md#GET /me/todo/lists/delta",
    path: "/me/todo/lists/delta", pagingKey: "$skiptoken", taskData: "listDelta", fields: taskFields("listDelta"),
    produces: { field: "id", kind: "tasks.todo.deltaList" }, example: {},
    label: { en: "Track To Do list changes", es: "Ver cambios en listas de To Do", ja: "To Do リストの変更を確認" },
    description: "Read changes to your lists and their sharing flags. Microsoft requires Tasks.ReadWrite for this read. IDs are temporary.",
    terms: "list changes removed delta listas eliminadas cambios リスト 変更 削除 差分",
  }),
];

export const reads: readonly ReadContract[] = [
  defineRead({
    ...todo, op: "tasks.todo.lists", operationId: "me.todo.ListLists", documentation: "todo-list-lists",
    path: "/me/todo/lists", fields: todoList, produces: { field: "id", kind: "tasks.todo.list" },
    label: { en: "List To Do lists", es: "Ver listas de To Do", ja: "To Do のリスト一覧" },
    description: "Read your To Do list names, including shared lists, with ownership and sharing flags.",
    terms: "task lists shared listas compartidas 共有リスト", example: { limit: 5 },
  }),
  defineRead({
    ...todo, ...inList, op: "tasks.todo.list", paging: "single",
    operationId: "me.todo.GetLists", documentation: "todotasklist-get",
    path: "/me/todo/lists/{todoTaskList-id}", fields: todoList,
    label: { en: "Check a To Do list", es: "Consultar una lista de To Do", ja: "To Do リストの確認" },
    description: "Check the selected To Do list’s name, ownership and sharing status.",
    terms: "list owner shared propietario compartida 所有者 共有",
  }),
  defineRead({
    ...todo, ...inList, op: "tasks.todo.tasks", operationId: "me.todo.lists.ListTasks",
    documentation: "todotasklist-list-tasks", path: "/me/todo/lists/{todoTaskList-id}/tasks",
    fields: todoTask, produces: { field: "id", kind: "tasks.todo.task" },
    label: { en: "List To Do tasks", es: "Ver tareas de To Do", ja: "To Do のタスク一覧" },
    description: "Read titles, status, importance and due dates in a selected To Do list, including a shared list.",
    terms: "tasks due priority tareas vencimiento prioridad タスク 期限 重要度",
  }),
  defineRead({
    ...todo, ...inList, ...noQuery, op: "tasks.todo.taskDelta", documentation: "todotask-delta",
    operationId: "v1.0:api/todotask-delta.md#GET /me/todo/lists/{}/tasks/delta",
    path: "/me/todo/lists/{todoTaskList-id}/tasks/delta", pagingKey: "$skiptoken",
    fields: taskFields("todoDelta"), taskData: "todoDelta", produces: { field: "id", kind: "tasks.todo.deltaTask" },
    label: { en: "Track To Do task changes", es: "Ver cambios de tareas de To Do", ja: "To Do タスクの変更を確認" },
    description: "Read changes to tasks in one To Do list. Use cursor for more pages and deltaCursor for a later round. IDs are temporary.",
    terms: "changed tasks removals updates delta cambios tareas eliminadas タスク 変更 削除 差分",
  }),
  defineRead({
    ...todo, ...inTodoTask, op: "tasks.todo.task", paging: "single",
    operationId: "me.todo.lists.GetTasks", documentation: "todotask-get",
    path: "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}",
    fields: { ...todoTask, startDateTime: date, completedDateTime: date, isReminderOn: "boolean" },
    label: { en: "Check a To Do task", es: "Consultar una tarea de To Do", ja: "To Do タスクの確認" },
    description: "Read one To Do task’s schedule, priority, reminder state and completion.",
    terms: "task completion reminder tarea completada recordatorio タスク 完了 リマインダー",
  }),
  defineRead({
    ...todo, ...inTodoTask, ...noQuery, op: "tasks.todo.checklist",
    operationId: "me.todo.lists.tasks.ListChecklistItems", documentation: "todotask-list-checklistitems",
    path: "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/checklistItems",
    fields: step,
    produces: { field: "id", kind: "tasks.todo.step" },
    label: { en: "Read To Do checklist", es: "Ver pasos de To Do", ja: "To Do のチェックリスト" },
    description: "Read checklist steps and check marks on the selected To Do task.",
    terms: "steps checklist pasos subtareas ステップ チェックリスト",
  }),
  defineRead({
    ...todo, ...todoChild("stepId", "checklistItem-id", "tasks.todo.step", "tasks.todo.checklist"),
    op: "tasks.todo.step", operationId: "me.todo.lists.tasks.GetChecklistItems", documentation: "checklistitem-get",
    path: todoTaskPath + "/checklistItems/{checklistItem-id}", paging: "single",
    fields: { ...step, checkedDateTime: text, createdDateTime: "string" },
    label: { en: "Check a To Do step’s status", es: "Consultar el estado de un paso de To Do", ja: "To Do ステップの状態を確認" },
    description: "Read one step’s name, check mark, creation time and completion time on its original To Do task.",
    terms: "step checklist completion time paso lista de comprobación ステップ チェック 時刻",
  }),
  defineRead({
    ...todo, ...inTodoTask, revision: "3", op: "tasks.todo.references",
    operationId: "me.todo.lists.tasks.ListLinkedResources", documentation: "todotask-list-linkedresources",
    path: "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/linkedResources",
    fields: reference, produces: { field: "id", kind: "tasks.todo.reference" },
    label: { en: "List To Do references", es: "Ver referencias de To Do", ja: "To Do の参照一覧" },
    description: "Read reference names and source apps for one To Do task. Links stay hidden.",
    terms: "references linked resources referencias recursos vinculados 関連リソース 参照",
  }),
  defineRead({
    ...todo, ...todoChild("referenceId", "linkedResource-id", "tasks.todo.reference", "tasks.todo.references"),
    revision: "2", op: "tasks.todo.reference", operationId: "me.todo.lists.tasks.GetLinkedResources", documentation: "linkedresource-get",
    path: todoTaskPath + "/linkedResources/{linkedResource-id}", paging: "single", fields: reference,
    label: { en: "Check a To Do reference", es: "Consultar una referencia de To Do", ja: "To Do の参照を確認" },
    description: "Read the current label and app of one To Do reference. The destination and external ID stay hidden.",
    terms: "linked resource reference source app recurso vinculado aplicación 参照 関連リソース アプリ",
  }),
  defineRead({
    ...todo, ...inTodoTask, revision: "2", op: "tasks.todo.attachments",
    operationId: "me.todo.lists.tasks.ListAttachments", documentation: "todotask-list-attachments",
    path: "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/attachments",
    fields: attachment, produces: { field: "id", kind: "tasks.todo.attachment" },
    label: { en: "List To Do attachments", es: "Ver adjuntos de To Do", ja: "To Do の添付ファイル一覧" },
    description: "Read attachment names, sizes and file types on one To Do task.",
    terms: "attachments files adjuntos archivos 添付 ファイル",
  }),
  defineRead({
    ...todo, ...todoChild("attachmentId", "attachmentBase-id", "tasks.todo.attachment", "tasks.todo.attachments"),
    op: "tasks.todo.attachment", operationId: "me.todo.lists.tasks.GetAttachments", documentation: "taskfileattachment-get",
    path: todoTaskPath + "/attachments/{attachmentBase-id}", paging: "single", fields: { ...attachment, lastModifiedDateTime: text },
    label: { en: "Check a To Do attachment", es: "Consultar un adjunto de To Do", ja: "To Do の添付ファイルを確認" },
    description: "Read a selected To Do attachment’s name, type, size and last modification time. File contents stay hidden.",
    terms: "attachment metadata modified time adjunto modificación 添付ファイル 更新日時",
  }),
  defineRead({
    ...planner, ...joinedGroup, op: "tasks.planner.groupPlans", operationId: "groups.planner.ListPlans",
    documentation: "plannergroup-list-plans", path: "/groups/{group-id}/planner/plans",
    fields: planSummary, matchArgs: { owner: "teamId" },
    label: { en: "List group plans", es: "Ver planes del grupo", ja: "グループのプラン一覧" },
    description: "Read basic plan titles and creation dates for the group behind a team you joined.",
    terms: "group owner team equipo grupo 所有 グループ チーム",
  }),
  defineRead({
    ...planner, ...joinedGroup, ...noQuery, version: "beta", op: "tasks.planner.groupPlanDelta",
    documentation: "plannerplan-delta", operationId: "beta:api/plannerplan-delta.md#GET /groups/{}/planner/plans/delta",
    path: "/groups/{group-id}/planner/plans/delta", pagingKey: "$skipToken", matchArgs: { "container.containerId": "teamId" },
    fields: taskFields("groupPlanDelta"), taskData: "groupPlanDelta", produces: { field: "id", kind: "tasks.planner.deltaGroupPlan" },
    label: { en: "Track group plan changes", es: "Ver cambios de planes del grupo", ja: "グループのプラン変更を確認" },
    description: "Read basic plan changes for a joined team’s group. Use cursor for more pages and deltaCursor for a later round. IDs are temporary.",
    terms: "group plans changes delta planes grupo cambios グループ プラン 変更 差分",
  }),
  defineRead({
    ...planner, ...joinedChannel, ...noQuery, version: "beta", revision: "2", op: "tasks.planner.channelPlans",
    operationId: "teams.channels.planner.ListPlans", documentation: "teamschannelplanner-list-plans",
    path: "/teams/{team-id}/channels/{channel-id}/planner/plans", fields: planSummary,
    label: { en: "List shared channel plans", es: "Ver planes del canal compartido", ja: "共有チャネルのプラン一覧" },
    description: "Read basic plan titles and creation dates in a selected shared Teams channel.",
    terms: "channel shared Teams canal compartido チャネル 共有",
  }),
  defineRead({
    ...unified, target: "users", ownPlanner: true, op: "tasks.planner.unifiedPlans",
    operationId: "users.planner.ListPlans_v2", documentation: "planneruser-list-plans_v2",
    path: "/users/{user-id}/planner/plans_v2", fields: unifiedPlan, produces: unifiedPlanRef,
    label: { en: "List my Unified plans", es: "Ver mis planes unificados", ja: "自分の統合プラン一覧" },
    description: "Read the names of Planner Unified plans associated with your signed-in account.",
    terms: "Planner Unified my plans mis planes unificados 自分の統合プラン", example: { limit: 5 },
  }),
  defineRead({
    ...unified, target: "users", ownPlanner: true, op: "tasks.planner.unifiedAssigned",
    operationId: "users.planner.ListTasks_v2", documentation: "planneruser-list-tasks_v2",
    path: "/users/{user-id}/planner/tasks_v2", fields: unifiedTask, produces: unifiedTaskRef,
    label: { en: "List my assigned Unified tasks", es: "Ver mis tareas unificadas asignadas", ja: "自分に割り当てられた統合タスク一覧" },
    description: "Read names and status of Planner Unified tasks assigned to your signed-in account.",
    terms: "Planner Unified assigned to me tareas asignadas 自分に割り当て 統合タスク", example: { limit: 5 },
  }),
  defineRead({
    ...unified, ...joinedGroup, revision: "2", op: "tasks.planner.unifiedGroupPlans", operationId: "groups.planner.ListPlans_v2",
    documentation: "plannergroup-list-plans_v2", path: "/groups/{group-id}/planner/plans_v2",
    fields: unifiedPlan, produces: unifiedPlanRef, matchArgs: { "container.containerId": "teamId" },
    label: { en: "List Unified group plans", es: "Ver planes unificados del grupo", ja: "グループの統合プラン一覧" },
    description: "Read Planner Unified plan names for the group behind a joined team. Select a plan to inspect its tasks.",
    terms: "Planner Unified group plans grupo planes unificados グループ 統合プラン",
  }),
  defineRead({
    ...unified, ...joinedChannel, revision: "2", op: "tasks.planner.unifiedChannelPlans",
    operationId: "teams.channels.planner.ListPlans_v2", documentation: "teamschannelplanner-list-plans_v2",
    path: "/teams/{team-id}/channels/{channel-id}/planner/plans_v2",
    fields: unifiedPlan, produces: unifiedPlanRef, matchArgs: { "container.containerId": "channelId" },
    label: { en: "List Unified channel plans", es: "Ver planes unificados del canal", ja: "チャネルの統合プラン一覧" },
    description: "Read Planner Unified plan names for a channel in a joined team. Select a plan to inspect its tasks.",
    terms: "Planner Unified channel plans canal planes unificados チャネル 統合プラン",
  }),
  defineRead({
    ...unified, ...inUnifiedPlan, op: "tasks.planner.unifiedPlan", paging: "single",
    operationId: "planner.GetPlans_v2", documentation: "plan-get", path: "/planner/plans_v2/{plan-id}",
    fields: { ...unifiedPlan, lastModifiedDateTime: text, hasChat: { nullable: "boolean" } },
    label: { en: "Check a Unified plan", es: "Consultar un plan unificado", ja: "統合プランの確認" },
    description: "Check the name, modification time and chat availability of one Planner Unified plan.",
    terms: "Planner Unified modified chat plan unificado modificación 統合プラン 更新 チャット",
  }),
  defineRead({
    ...unified, ...inUnifiedPlan, op: "tasks.planner.unifiedBuckets", operationId: "planner.plans_v2.ListBuckets",
    documentation: "plan-list-buckets", path: "/planner/plans_v2/{plan-id}/buckets",
    fields: { displayName: "string", lastModifiedDateTime: text }, matchArgs: { planId: "unifiedPlanId" },
    label: { en: "List Unified buckets", es: "Ver depósitos del plan unificado", ja: "統合プランのバケット一覧" },
    description: "Read bucket names and modification times in one Planner Unified plan.",
    terms: "Planner Unified buckets depósitos plan unificado 統合プラン バケット",
  }),
  defineRead({
    ...unified, ...inUnifiedPlan, op: "tasks.planner.unifiedTasks", operationId: "planner.plans_v2.ListTasks",
    documentation: "plan-list-tasks", path: "/planner/plans_v2/{plan-id}/tasks",
    fields: unifiedTask, produces: unifiedTaskRef, matchArgs: { planId: "unifiedPlanId" },
    label: { en: "List Unified plan tasks", es: "Ver tareas del plan unificado", ja: "統合プランのタスク一覧" },
    description: "Read task names and status in one Planner Unified plan.",
    terms: "Planner Unified tasks status tareas plan unificado estado 統合プラン タスク 状態",
  }),
  defineRead({
    ...unified, op: "tasks.planner.unifiedTask", paging: "single", operationId: "planner.GetTasks_v2",
    documentation: "task-get", path: "/planner/tasks_v2/{task-id}",
    args: { unifiedTaskId: "id" }, ids: { "task-id": "unifiedTaskId" },
    consumes: { unifiedTaskId: { kind: unifiedTaskRef.kind, global: true, from: ["tasks.planner.unifiedTasks", "tasks.planner.unifiedAssigned"] } },
    example: { unifiedTaskId: "00000000-0000-4000-8000-000000000003" },
    fields: { ...unifiedTask, percentComplete: "number", priority: "number", completedDateTime: text },
    label: { en: "Check a Unified task", es: "Consultar una tarea unificada", ja: "統合タスクの確認" },
    description: "Check status, progress, priority and completion time on one Planner Unified task.",
    terms: "Planner Unified progress priority progreso prioridad 統合タスク 進捗 優先度",
  }),
  defineRead({
    ...mine, op: "tasks.planner.assigned", operationId: "me.planner.ListTasks",
    documentation: "planneruser-list-tasks", path: "/me/planner/tasks", fields: task, produces: taskReference,
    label: { en: "My Planner assignments", es: "Mis tareas asignadas en Planner", ja: "Planner の自分の担当タスク" },
    description: "Read Planner tasks assigned to you, including progress and due dates.",
    terms: "assigned to me tasks mis tareas asignadas 自分に割り当てられたタスク", example: { limit: 5 },
  }),
  defineRead({
    ...mine, version: "beta", op: "tasks.planner.myDay", operationId: "me.planner.ListMyDayTasks",
    documentation: "planneruser-list-mydaytasks", path: "/me/planner/myDayTasks",
    fields: { ...task, isOnMyDay: { nullable: "boolean" } }, produces: taskReference,
    label: { en: "Planner My Day", es: "Mi día en Planner", ja: "Planner の今日の予定" },
    description: "Read Planner My Day, including tasks you chose and tasks due today.",
    terms: "my day today mi día hoy 今日の予定 今日のタスク", example: { limit: 5 },
  }),
  defineRead({
    ...mine, op: "tasks.planner.plans", operationId: "me.planner.ListPlans",
    documentation: "planneruser-list-plans", path: "/me/planner/plans", fields: plan,
    produces: { field: "id", kind: "tasks.planner.plan" },
    label: { en: "My shared Planner plans", es: "Planes de Planner compartidos conmigo", ja: "共有された Planner プラン" },
    description: "Read titles and creation times of basic Planner plans shared with you.",
    terms: "shared plans planes compartidos 共有プラン", example: { limit: 5 },
  }),
  defineRead({
    ...mine, op: "tasks.planner.favorites", version: "beta", operationId: "me.planner.ListFavoritePlans",
    documentation: "planneruser-list-favoriteplans", path: "/me/planner/favoritePlans", fields: planSummary,
    label: { en: "My favorite Planner plans", es: "Mis planes favoritos de Planner", ja: "Planner のお気に入りプラン" },
    description: "Read titles and creation times of your favorite Planner plans.",
    terms: "favorites pinned plans favoritos destacados お気に入り ピン留め", example: { limit: 5 },
  }),
  defineRead({
    ...mine, op: "tasks.planner.recentPlans", version: "beta", operationId: "me.planner.ListRecentPlans",
    documentation: "planneruser-list-recentplans", path: "/me/planner/recentPlans", fields: planSummary,
    label: { en: "My recent Planner plans", es: "Mis planes recientes de Planner", ja: "Planner の最近のプラン" },
    description: "Read titles and creation times of your recent Planner plans.",
    terms: "recent plans planes recientes 最近のプラン", example: { limit: 5 },
  }),
  defineRead({
    ...planner, ...inPlan, op: "tasks.planner.plan", paging: "single", operationId: "planner.GetPlans",
    documentation: "plannerplan-get", path: "/planner/plans/{plannerPlan-id}", fields: plan,
    matchArgs: { id: "plannerPlanId" },
    label: { en: "Check a Planner plan", es: "Consultar un plan de Planner", ja: "Planner プランの確認" },
    description: "Check the current title and creation time of one shared basic Planner plan.",
    terms: "shared plan title plan compartido título 共有プラン タイトル",
  }),
  defineRead({
    ...planner, ...inPlan, op: "tasks.planner.labels", paging: "single", operationId: "planner.plans.GetDetails",
    documentation: "plannerplandetails-get", path: "/planner/plans/{plannerPlan-id}/details",
    fields: { categoryDescriptions: { nullable: categoryDescriptions } }, matchArgs: { id: "plannerPlanId" },
    label: { en: "Read Planner labels", es: "Ver etiquetas de Planner", ja: "Planner ラベルの確認" },
    description: "Read category labels in a selected Planner plan. Sharing identities stay hidden.",
    terms: "plan details categories labels categorías etiquetas カテゴリ ラベル",
  }),
  defineRead({
    ...planner, ...inBucket, op: "tasks.planner.bucket", paging: "single", operationId: "planner.GetBuckets",
    documentation: "plannerbucket-get", path: "/planner/buckets/{plannerBucket-id}", fields: { id: "id", name: "string" },
    label: { en: "Check a Planner bucket", es: "Consultar un depósito de Planner", ja: "Planner バケットの確認" },
    description: "Check the current name of one bucket from a selected basic Planner plan.",
    terms: "board bucket name nombre del depósito ボード バケット名",
  }),
  defineRead({
    ...planner, ...inPlan, op: "tasks.planner.buckets", operationId: "planner.plans.ListBuckets",
    documentation: "plannerplan-list-buckets", path: "/planner/plans/{plannerPlan-id}/buckets",
    fields: { id: "id", name: "string" }, produces: { field: "id", kind: "tasks.planner.bucket" },
    label: { en: "List Planner buckets", es: "Ver depósitos de Planner", ja: "Planner のバケット一覧" },
    description: "Read the buckets in a selected basic Planner plan.",
    terms: "buckets board depósitos tablero バケット ボード",
  }),
  defineRead({
    ...planner, ...inPlan, ...noQuery, version: "beta", op: "tasks.planner.bucketDelta", documentation: "plannerbucket-delta",
    operationId: "beta:api/plannerbucket-delta.md#GET /planner/plans/{}/buckets/delta",
    path: "/planner/plans/{plannerPlan-id}/buckets/delta", pagingKey: "$skipToken",
    fields: taskFields("bucketDelta"), taskData: "bucketDelta", produces: { field: "id", kind: "tasks.planner.deltaBucket" },
    label: { en: "Track Planner bucket changes", es: "Ver cambios en depósitos de Planner", ja: "Planner バケットの変更を確認" },
    description: "Read bucket changes in one Planner plan. Use cursor for more pages and deltaCursor for a later round. IDs are temporary.",
    terms: "bucket board changes delta cambios depósitos tablero バケット 変更 差分",
  }),
  defineRead({
    ...planner, ...inPlan, version: "beta", op: "tasks.planner.usageRights", documentation: "plannerplan-getusagerights",
    operationId: "beta:api/plannerplan-getusagerights.md#GET /planner/plans/{}/getUsageRights",
    path: "/planner/plans/{plannerPlan-id}/getUsageRights", skipSelect: true, paging: "single",
    fields: { hasSensitivityLabel: "boolean", usageRights: { nullable: {
      allowView: "boolean", allowEdit: "boolean", allowPrint: "boolean", allowCopy: "boolean", allowExport: "boolean",
    } } },
    label: { en: "Check Planner usage rights", es: "Consultar derechos de uso de Planner", ja: "Planner の使用権限を確認" },
    description: "Read the selected plan’s sensitivity label status and reported usage rights. This grants no access or additional permissions.",
    terms: "sensitivity label rights copy print export derechos uso etiqueta confidencialidad 秘密度ラベル 使用権限",
  }),
  defineRead({
    ...planner, ...inPlan, op: "tasks.planner.planTasks", operationId: "planner.plans.ListTasks",
    documentation: "plannerplan-list-tasks", path: "/planner/plans/{plannerPlan-id}/tasks", fields: task,
    produces: taskReference,
    label: { en: "List tasks in a Planner plan", es: "Ver tareas de un plan de Planner", ja: "Planner プラン内のタスク一覧" },
    description: "Read tasks across the selected basic Planner plan, including other people’s assignments.",
    terms: "plan tasks progress tareas del plan progreso プラン タスク 進捗",
  }),
  defineRead({
    ...planner, op: "tasks.planner.bucketTasks", operationId: "planner.buckets.ListTasks",
    documentation: "plannerbucket-list-tasks", path: "/planner/buckets/{plannerBucket-id}/tasks",
    ...inBucket, matchArgs: { bucketId: "plannerBucketId" }, fields: task, produces: taskReference,
    label: { en: "List tasks in a Planner bucket", es: "Ver tareas de un depósito de Planner", ja: "Planner バケット内のタスク一覧" },
    description: "Read tasks and progress in the selected Planner bucket, including other people’s assignments.",
    terms: "bucket tasks tareas del depósito バケット タスク",
  }),
  defineRead({
    ...planner, ...inPlannerTask, op: "tasks.planner.task", paging: "single",
    operationId: "planner.GetTasks", documentation: "plannertask-get", path: "/planner/tasks/{plannerTask-id}",
    fields: { ...task, priority: nullableNumber, completedDateTime: text, checklistItemCount: nullableNumber,
      activeChecklistItemCount: nullableNumber, referenceCount: nullableNumber, hasDescription: { nullable: "boolean" } },
    label: { en: "Check a Planner task", es: "Consultar una tarea de Planner", ja: "Planner タスクの確認" },
    description: "Read a Planner task’s priority, progress, completion time, checklist counts and reference count.",
    terms: "task details priority checklist detalles prioridad lista de comprobación タスク詳細 優先度 チェックリスト",
  }),
  defineRead({
    ...planner, ...inPlan, version: "beta", revision: "2", op: "tasks.planner.goals", operationId: "planner.plans.ListGoals",
    documentation: "plannerplan-list-goals", path: "/planner/plans/{plannerPlan-id}/goals",
    fields: goal, produces: { field: "id", kind: "tasks.planner.goal" },
    label: { en: "List Planner goals", es: "Ver objetivos de Planner", ja: "Planner の目標一覧" },
    description: "Read goal names, status, priority and dates in a selected Planner plan.",
    terms: "goals objectives objetivos metas 目標 ゴール",
  }),
  defineRead({
    ...planner, version: "beta", op: "tasks.planner.goal", paging: "single", operationId: "planner.GetGoals",
    documentation: "plannergoal-get", path: "/planner/goals/{plannerGoal-id}", fields: goal,
    args: { plannerGoalId: "id" }, ids: { "plannerGoal-id": "plannerGoalId" },
    consumes: { plannerGoalId: { kind: "tasks.planner.goal", from: ["tasks.planner.goals"], global: true } },
    label: { en: "Check a Planner goal", es: "Consultar un objetivo de Planner", ja: "Planner の目標を確認" },
    description: "Check the current name, status, priority and dates of a selected Planner goal.",
    terms: "goal objective progress status objetivo progreso estado 目標 進捗 状態", example: { plannerGoalId: "Goal012345678901234567890123" },
  }),
  defineRead({
    ...planner, ...inPlan, ...noQuery, version: "beta", revision: "2", op: "tasks.planner.history",
    operationId: "planner.plans.ListHistoryItems", documentation: "plannerplan-list-historyitems",
    path: "/planner/plans/{plannerPlan-id}/historyItems",
    fields: {
      entityType: "string", eventType: "string", occurredDateTime: text, oldData: snapshot, newData: snapshot,
      actor: { optional: { nullable: { user: actorName, application: actorName } } },
    },
    label: { en: "Planner task history", es: "Historial de tareas de Planner", ja: "Planner のタスク履歴" },
    description: "Read Planner history with available actor names and changes to task titles, progress, priority and dates.",
    terms: "history changes activity historial cambios actividad 履歴 変更 アクティビティ",
  }),
  defineRead({
    ...mine, ...noQuery, version: "beta", op: "tasks.planner.assignedDelta",
    operationId: "beta:api/plannertask-delta.md#GET /me/planner/tasks/delta",
    documentation: "plannertask-delta", path: "/me/planner/tasks/delta", pagingKey: "$skipToken",
    taskData: "delta", fields: taskFields("delta"), produces: { field: "id", kind: "tasks.planner.deltaTask" },
    label: { en: "My Planner assignment changes", es: "Cambios en mis tareas de Planner", ja: "Planner の自分の担当タスクの変更" },
    description: "Read changes to Planner tasks assigned to you. Use cursor for more pages or deltaCursor for a later round. IDs are temporary.",
    terms: "changes delta assignments removed cambios asignaciones eliminadas 担当タスク 差分 削除", example: {},
  }),
  defineRead({
    ...planner, ...inPlannerTask, version: "beta", op: "tasks.planner.assignments", paging: "single", skipSelect: true,
    operationId: "planner.GetTasks", documentation: "plannertask-get", path: "/planner/tasks/{plannerTask-id}",
    matchArgs: { id: "plannerTaskId" }, taskData: "assignments", fields: taskFields("assignments"),
    label: { en: "Check Planner assignments", es: "Consultar asignaciones de Planner", ja: "Planner の担当状況を確認" },
    description: "Check whether you are assigned to a task, the number of assignees and assignment times. Other identities stay hidden.",
    terms: "assigned to me assignee count asignada a mí responsables 自分の担当 担当者数",
  }),
  defineRead({
    ...planner, ...inPlannerTask, op: "tasks.planner.details", paging: "single", skipSelect: true,
    operationId: "planner.tasks.GetDetails", documentation: "plannertaskdetails-get",
    path: "/planner/tasks/{plannerTask-id}/details", taskData: "details",
    matchArgs: { id: "plannerTaskId" }, fields: taskFields("details"),
    label: { en: "Read Planner task details", es: "Ver detalles de una tarea de Planner", ja: "Planner タスクの詳細を確認" },
    description: "Read a Planner task’s description, checklist and reference labels. Reference URLs and identities stay hidden.",
    terms: "details description checklist references detalles descripción pasos referencias 詳細 チェックリスト 参照",
  }),
  defineRead({
    ...planner, ...inPlannerTask, ...noQuery, version: "beta", revision: "2", op: "tasks.planner.comments",
    operationId: "planner.tasks.ListMessages", documentation: "plannertask-list-messages",
    path: "/planner/tasks/{plannerTask-id}/messages", pagingKey: "$skipToken",
    matchArgs: { parentEntityId: "plannerTaskId" }, taskData: "comments", fields: taskFields("comments"),
    label: { en: "Read Planner comments", es: "Ver comentarios de Planner", ja: "Planner のコメントを確認" },
    description: "Read comment times and plain text on a Planner task. Text is hidden for deleted or unsupported messages.",
    terms: "comments messages comentarios mensajes コメント メッセージ",
  }),
];
