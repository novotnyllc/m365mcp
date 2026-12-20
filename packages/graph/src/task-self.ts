import type { ReadSpec } from "./contracts.ts";
import { taskFields, taskLabel } from "./task-data.ts";

// These are separate delegated selectors. A /users route never consumes a
// /me reference and cannot issue one. Only the grant supplies the subject.
const common = {
  revision: "1", version: "v1.0", method: "GET", effect: "read", target: "users", taskSelf: true,
  scope: "Tasks.Read", paging: "page", example: {},
} as const;
const todo = { ...common, topic: "tasks.todo", source: "To Do" } as const;
const planner = { ...common, topic: "tasks.planner", source: "Planner" } as const;
const root = "/users/{user-id}";
const lists = root + "/todo/lists";
const list = lists + "/{todoTaskList-id}";
const tasks = list + "/tasks";
const task = tasks + "/{todoTask-id}";
const text = { nullable: "string" } as const;
const date = { nullable: { dateTime: "string", timeZone: text } } as const;
const listFields = { id: "id", displayName: text, isOwner: "boolean", isShared: "boolean", wellknownListName: "string" } as const;
const taskFieldsTodo = { id: "id", title: text, status: "string", importance: "string", dueDateTime: date } as const;
const checklistFields = { id: "id", displayName: text, isChecked: { nullable: "boolean" } } as const;
const linkedFields = { id: "id", displayName: text, applicationName: text } as const;
const attachmentFields = { id: "id", name: text, size: "number", contentType: text } as const;
const summary = { title: "string", percentComplete: { nullable: "number" }, dueDateTime: text } as const;
const plan = { title: "string", createdDateTime: text } as const;
const bounded = { skipTop: true, skipSelect: true } as const;
const inList = {
  args: { todoListId: "id" }, ids: { "todoTaskList-id": "todoListId" }, example: { todoListId: "list" },
  consumes: { todoListId: { kind: "tasks.todo.self.list", from: ["tasks.todo.self.lists"] } },
} as const;
const inTask = {
  args: { ...inList.args, todoTaskId: "id" }, ids: { ...inList.ids, "todoTask-id": "todoTaskId" },
  example: { ...inList.example, todoTaskId: "task" },
  consumes: { ...inList.consumes, todoTaskId: { kind: "tasks.todo.self.task", from: ["tasks.todo.self.tasks"], parents: ["todoListId"] } },
} as const;
function child(key: string, slot: string, kind: string, from: string) {
  return {
    args: { ...inTask.args, [key]: "id" }, ids: { ...inTask.ids, [slot]: key },
    example: { ...inTask.example, [key]: "item" },
    consumes: { ...inTask.consumes, [key]: {
      kind: "tasks.todo.self." + kind, from: ["tasks.todo.self." + from], parents: ["todoListId", "todoTaskId"],
    } },
  } as const;
}

function labels(en: string, es: string, ja: string, description: string) {
  const label = { en: en + " (signed-in user ID)", es: es + " (id. del usuario actual)", ja: ja + "（サインイン中のユーザー ID）" };
  return { label, description, terms: [en, es, ja].join(" ") };
}

const accountReads: readonly ReadSpec[] = [
  {
    ...todo, op: "tasks.todo.self.lists", path: lists, operationId: "users.todo.ListLists", documentation: "todo-list-lists",
    fields: listFields, produces: { field: "id", kind: "tasks.todo.self.list" },
    ...labels("My To Do lists", "Mis listas de To Do", "自分の To Do リスト", "Read names and sharing flags for lists in your signed-in account."),
  },
  {
    ...todo, ...inList, op: "tasks.todo.self.list", path: list, operationId: "users.todo.GetLists", documentation: "todotasklist-get",
    fields: listFields, paging: "single",
    ...labels("My To Do list status", "Estado de mi lista de To Do", "自分の To Do リストの状態", "Check ownership and sharing on one selected list."),
  },
  {
    ...todo, ...bounded, op: "tasks.todo.self.listDelta", path: lists + "/delta", scope: "Tasks.ReadWrite",
    operationId: "v1.0:api/todotasklist-delta.md#GET /users/{}/todo/lists/delta", documentation: "todotasklist-delta",
    taskData: "listDelta", fields: taskFields("listDelta"), pagingKey: "$skiptoken", produces: { field: "id", kind: "tasks.todo.self.deltaList" },
    ...labels("My list changes", "Cambios en mis listas", "自分のリストの変更", "Read list changes in your account. Microsoft requires Tasks.ReadWrite for this GET. IDs are temporary."),
  },
  {
    ...todo, ...inList, op: "tasks.todo.self.tasks", path: tasks, operationId: "users.todo.lists.ListTasks",
    documentation: "todotasklist-list-tasks", fields: taskFieldsTodo, produces: { field: "id", kind: "tasks.todo.self.task" },
    ...labels("My list’s tasks", "Tareas de mi lista", "自分のリストのタスク", "Read task titles, priority and due dates on your selected list, including shared tasks."),
  },
  {
    ...todo, ...inList, ...bounded, op: "tasks.todo.self.taskDelta", path: tasks + "/delta", documentation: "todotask-delta",
    operationId: "v1.0:api/todotask-delta.md#GET /users/{}/todo/lists/{}/tasks/delta", taskData: "todoDelta",
    fields: taskFields("todoDelta"), pagingKey: "$skiptoken", produces: { field: "id", kind: "tasks.todo.self.deltaTask" },
    ...labels("My task changes", "Cambios en mis tareas", "自分のタスクの変更", "Read task changes for one list in your account. IDs are temporary."),
  },
  {
    ...todo, ...inTask, op: "tasks.todo.self.task", path: task, operationId: "users.todo.lists.GetTasks", documentation: "todotask-get",
    fields: { ...taskFieldsTodo, startDateTime: date, completedDateTime: date, isReminderOn: "boolean" }, paging: "single",
    ...labels("My To Do task status", "Estado de mi tarea de To Do", "自分の To Do タスクの状態", "Read the schedule and status of a task on the selected list."),
  },
  {
    ...todo, ...inTask, ...bounded, op: "tasks.todo.self.checklist", path: task + "/checklistItems",
    operationId: "users.todo.lists.tasks.ListChecklistItems", documentation: "todotask-list-checklistitems",
    fields: checklistFields, produces: { field: "id", kind: "tasks.todo.self.step" },
    ...labels("My To Do checklist", "Pasos de mi tarea", "自分の To Do チェックリスト", "Read step labels and completion on one task in your account."),
  },
  {
    ...todo, ...child("stepId", "checklistItem-id", "step", "checklist"), op: "tasks.todo.self.step",
    path: task + "/checklistItems/{checklistItem-id}", operationId: "users.todo.lists.tasks.GetChecklistItems",
    documentation: "checklistitem-get", fields: { ...checklistFields, checkedDateTime: text, createdDateTime: "string" }, paging: "single",
    ...labels("My step status", "Estado de mi paso", "自分のステップの状態", "Read the status and timestamps of one selected step."),
  },
  {
    ...todo, ...inTask, op: "tasks.todo.self.references", path: task + "/linkedResources",
    operationId: "users.todo.lists.tasks.ListLinkedResources", documentation: "todotask-list-linkedresources",
    fields: linkedFields, produces: { field: "id", kind: "tasks.todo.self.reference" },
    ...labels("My task references", "Referencias de mi tarea", "自分のタスクの参照", "Read linked labels and app names. Destinations stay hidden."),
  },
  {
    ...todo, ...child("referenceId", "linkedResource-id", "reference", "references"), op: "tasks.todo.self.reference",
    path: task + "/linkedResources/{linkedResource-id}", operationId: "users.todo.lists.tasks.GetLinkedResources",
    documentation: "linkedresource-get", fields: linkedFields, paging: "single",
    ...labels("My task reference", "Referencia de mi tarea", "自分のタスクの参照情報", "Check one task reference label and app without following any link."),
  },
  {
    ...todo, ...inTask, op: "tasks.todo.self.attachments", path: task + "/attachments",
    operationId: "users.todo.lists.tasks.ListAttachments", documentation: "todotask-list-attachments",
    fields: attachmentFields, produces: { field: "id", kind: "tasks.todo.self.attachment" },
    ...labels("My task attachments", "Adjuntos de mi tarea", "自分のタスクの添付一覧", "Read attachment metadata on one selected task."),
  },
  {
    ...todo, ...child("attachmentId", "attachmentBase-id", "attachment", "attachments"), op: "tasks.todo.self.attachment",
    path: task + "/attachments/{attachmentBase-id}", operationId: "users.todo.lists.tasks.GetAttachments",
    documentation: "taskfileattachment-get", fields: { ...attachmentFields, lastModifiedDateTime: text }, paging: "single",
    ...labels("My task attachment", "Adjunto de mi tarea", "自分のタスクの添付情報", "Check metadata and modification time for one attachment."),
  },
  {
    ...todo, ...child("attachmentId", "attachmentBase-id", "attachment", "attachments"), op: "tasks.todo.self.attachmentText",
    path: task + "/attachments/{attachmentBase-id}/$value", operationId: "users.todo.lists.tasks.GetAttachmentsContent",
    documentation: "taskfileattachment-get", fields: { text: "string" }, paging: "single", binary: "todoText",
    ...labels("My task attachment text", "Texto adjunto a mi tarea", "自分のタスクの添付テキスト",
      "Read one untrusted UTF-8 plain text attachment up to 4 KiB. Reject links and markup."),
  },
  {
    ...planner, op: "tasks.planner.self.plans", path: root + "/planner/plans", operationId: "users.planner.ListPlans",
    documentation: "planneruser-list-plans", fields: plan,
    ...labels("Plans shared with me", "Planes compartidos conmigo", "自分と共有されたプラン", "Read basic plan titles and creation dates for your account."),
  },
  {
    ...planner, op: "tasks.planner.self.assigned", path: root + "/planner/tasks", operationId: "users.planner.ListTasks",
    documentation: "planneruser-list-tasks", fields: summary,
    ...labels("My assigned Planner tasks", "Mis tareas asignadas en Planner", "自分の担当タスク", "Read titles, progress and deadlines on tasks assigned to your account."),
  },
  {
    ...planner, version: "beta", op: "tasks.planner.self.myDay", path: root + "/planner/myDayTasks", operationId: "users.planner.ListMyDayTasks",
    documentation: "planneruser-list-mydaytasks", fields: { ...summary, isOnMyDay: { nullable: "boolean" } },
    ...labels("My Day in Planner", "Mi día en Planner", "Planner の今日の予定", "Read tasks selected for My Day or due today."),
  },
  {
    ...planner, version: "beta", op: "tasks.planner.self.favorites", path: root + "/planner/favoritePlans", operationId: "users.planner.ListFavoritePlans",
    documentation: "planneruser-list-favoriteplans", fields: plan,
    ...labels("My favorite plans", "Mis planes favoritos", "お気に入りのプラン", "Read titles and creation times for Planner plans marked as favorites."),
  },
  {
    ...planner, version: "beta", op: "tasks.planner.self.recent", path: root + "/planner/recentPlans", operationId: "users.planner.ListRecentPlans",
    documentation: "planneruser-list-recentplans", fields: plan,
    ...labels("My recent plans", "Mis planes recientes", "自分の最近のプラン", "Read titles and creation times of recently viewed Planner plans."),
  },
  {
    ...planner, version: "beta", op: "tasks.planner.self.activity", path: root + "/planner", operationId: "users.GetPlanner",
    documentation: "planneruser-get", fields: taskFields("activity"), taskData: "activity", skipSelect: true, paging: "single",
    ...labels("My Planner activity", "Mi actividad en Planner", "自分の Planner 履歴", "Count returned favorite references and report recent access times. History may be incomplete."),
  },
  {
    ...planner, version: "beta", op: "tasks.planner.self.rosterPlans", path: root + "/planner/rosterPlans", operationId: "users.planner.ListRosterPlans",
    documentation: "planneruser-list-rosterplans", skipTop: true, fields: { ...plan, rosterId: "id" },
    produces: { field: "rosterId", kind: "tasks.planner.roster" },
    ...labels("My roster plans", "Planes de mis listas de miembros", "参加中の名簿のプラン", "Read plan titles and creation times for rosters you belong to. Select a roster to check its plans."),
  },
];

export function taskSelfSpecs() {
  return structuredClone(accountReads);
}

// Closed descriptors make the hidden identity slot unavailable to any other
// route, query, projection, or producer. Compare before adding compiler defaults.
const approved = new Map(accountReads.map(spec => [spec.op, JSON.stringify(spec)]));
export function checkTaskSelf(spec: ReadSpec) {
  if (approved.get(spec.op) !== JSON.stringify(spec)) throw new Error("Invalid task account selector");
}

export function projectTodoMetadata(op: string, item: Record<string, unknown>) {
  if (op === "tasks.todo.self.attachment" || op === "tasks.todo.self.attachments") {
    const type = item.contentType;
    if (typeof type !== "string" || !/^[a-z0-9!#$^_.+-]+\/[a-z0-9!#$^_.+-]+$/i.test(type)) item.contentType = null;
    const name = item.name;
    if (typeof name === "string" && /[:/\\@?%&=#<>\p{Cc}\p{Cf}]/u.test(name.normalize("NFKC"))) item.name = null;
  }
  if (op === "tasks.todo.reference" || op === "tasks.todo.references" ||
      op === "tasks.todo.self.reference" || op === "tasks.todo.self.references") {
    item.displayName = taskLabel(item.displayName);
    item.applicationName = taskLabel(item.applicationName);
  }
}
