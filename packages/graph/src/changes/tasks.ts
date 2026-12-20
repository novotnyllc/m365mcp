import { defineChange, type ChangeContract } from "../change.ts";
import { bindings } from "../reads/tasks.ts";

const { inList, inTodoTask, inPlan, inBucket, inPlannerTask } = bindings;
const base = { version: "v1.0", revision: "1", scope: "Tasks.ReadWrite" } as const;
const todo = { ...base, source: "To Do", topic: "tasks.todo", target: "me" } as const;
const planner = { ...base, source: "Planner", topic: "tasks.planner", target: "planner" } as const;
const create = { method: "POST", status: 201, guard: "reread" } as const;
const edit = { method: "PATCH", status: 200, guard: "reread" } as const;
const conditional = { method: "PATCH", status: 204, guard: "etag" } as const;
const remove = { method: "DELETE", status: 204, guard: "etag", fields: [] } as const;
const list = "/me/todo/lists/{todoTaskList-id}";
const todoTask = list + "/tasks/{todoTask-id}";
const step = todoTask + "/checklistItems/{checklistItem-id}";
const plan = "/planner/plans/{plannerPlan-id}";
const bucket = "/planner/buckets/{plannerBucket-id}";
const plannerTask = "/planner/tasks/{plannerTask-id}";

const onList = {
  ...todo, ids: inList.ids, consumes: inList.consumes,
  preflight: { path: list, display: "displayName", operationId: "me.todo.GetLists", documentation: "todotasklist-get" },
} as const;
const onTodoTask = {
  ...todo, ids: inTodoTask.ids, consumes: inTodoTask.consumes,
  preflight: { path: todoTask, display: "title", operationId: "me.todo.lists.GetTasks", documentation: "todotask-get" },
} as const;
const onStep = {
  ...todo, path: step, ids: { ...inTodoTask.ids, "checklistItem-id": "stepId" },
  consumes: { ...inTodoTask.consumes,
    stepId: { kind: "tasks.todo.step", from: ["tasks.todo.checklist"], parents: ["todoListId", "todoTaskId"] } },
  preflight: { path: step, display: "displayName", operationId: "me.todo.lists.tasks.GetChecklistItems", documentation: "checklistitem-get" },
} as const;
const createInPlan = {
  ...planner, ...create, ids: inPlan.ids, consumes: inPlan.consumes, parentField: "planId",
  preflight: { path: plan, display: "title", operationId: "planner.GetPlans", documentation: "plannerplan-get" },
} as const;
const onPlannerTask = {
  ...planner, path: plannerTask, ids: inPlannerTask.ids, consumes: inPlannerTask.consumes,
  preflight: { path: plannerTask, display: "title", operationId: "planner.GetTasks", documentation: "plannertask-get" },
} as const;
const editStep = {
  ...onStep, ...edit, operationId: "me.todo.lists.tasks.UpdateChecklistItems", documentation: "checklistitem-update",
} as const;

function listGuidance(consequence: string, verify: string) {
  return {
    consequence: consequence + " Anyone with access to this list can see the change and may receive notifications.",
    changed: "Check the latest list and task in To Do before requesting fresh approval.",
    reconcile: "Open To Do and " + verify + " Do not repeat the change while the outcome is uncertain.",
  };
}

function planGuidance(consequence: string, verify: string) {
  return {
    consequence: consequence + " People with access to this plan can see the change and may receive notifications.",
    changed: "Refresh the item in Planner and review its current version before requesting fresh approval.",
    reconcile: "Open Planner and " + verify + " Do not repeat the change while the outcome is uncertain.",
  };
}

export const changes: readonly ChangeContract[] = [
  defineChange({
    ...todo, ...create, guard: "create", op: "tasks.todo.createList", path: "/me/todo/lists",
    operationId: "me.todo.CreateLists", documentation: "todo-post-lists", fields: ["displayName"], ids: {}, consumes: {},
    label: { en: "Create a To Do list", es: "Crear una lista de To Do", ja: "To Do リストを作成" },
    terms: "create new list crear lista nueva 新しいリスト 作成", description: "Create an empty list in your To Do account.",
    example: { displayName: "Planning" },
    guidance: {
      consequence: "Create one list in your To Do account. No tasks or sharing invitations will be added.",
      changed: "Review the list name before requesting fresh approval.",
      reconcile: "Open To Do and look for the new list by name. Do not create it again while the outcome is uncertain.",
    },
  }),
  defineChange({
    ...onList, ...edit, op: "tasks.todo.renameList", path: list,
    operationId: "me.todo.UpdateLists", documentation: "todotasklist-update", fields: ["displayName"],
    label: { en: "Rename a To Do list", es: "Cambiar el nombre de una lista de To Do", ja: "To Do リスト名を変更" },
    terms: "rename list renombrar lista リスト名", description: "Rename the selected To Do list, including a shared list.",
    example: { ...inList.example, displayName: "Planning" },
    guidance: listGuidance("Rename this list.", "check the list name."),
  }),
  defineChange({
    ...onList, ...create, op: "tasks.todo.createTask", path: list + "/tasks",
    operationId: "me.todo.lists.CreateTasks", documentation: "todotasklist-post-tasks", fields: ["title"],
    label: { en: "Add a To Do task", es: "Agregar una tarea de To Do", ja: "To Do タスクを追加" },
    terms: "add task crear tarea タスク追加", description: "Create a task by title in the selected To Do list.",
    example: { ...inList.example, title: "Check estimates" },
    guidance: listGuidance("Add one task to this list.", "look for the new title in the selected list to avoid a duplicate."),
  }),
  defineChange({
    ...onTodoTask, ...edit, op: "tasks.todo.renameTask", path: todoTask,
    operationId: "me.todo.lists.UpdateTasks", documentation: "todotask-update", fields: ["title"],
    label: { en: "Rename a To Do task", es: "Cambiar el título de una tarea de To Do", ja: "To Do タスク名を変更" },
    terms: "rename task title cambiar título タスク名", description: "Change only the selected To Do task’s title.",
    example: { ...inTodoTask.example, title: "Review estimates" },
    guidance: listGuidance("Change this task’s title.", "check the title in the original list."),
  }),
  defineChange({
    ...onTodoTask, ...edit, op: "tasks.todo.completeTask", path: todoTask,
    operationId: "me.todo.lists.UpdateTasks", documentation: "todotask-update", fields: [], complete: "status" as const,
    label: { en: "Complete a To Do task", es: "Completar una tarea de To Do", ja: "To Do タスクを完了" },
    terms: "mark complete finalizar tarea タスク完了", description: "Mark the selected To Do task completed.",
    example: inTodoTask.example,
    guidance: listGuidance("Mark the task complete. A repeating task may generate its next occurrence.",
      "check completion on the original task and look for the next occurrence."),
  }),
  defineChange({
    ...onTodoTask, ...remove, op: "tasks.todo.deleteTask", path: todoTask,
    operationId: "me.todo.lists.DeleteTasks", documentation: "todotask-delete",
    label: { en: "Delete a To Do task", es: "Eliminar una tarea de To Do", ja: "To Do タスクを削除" },
    terms: "delete task eliminar tarea タスク削除", description: "Delete the selected To Do task for everyone on its list.",
    example: inTodoTask.example,
    guidance: listGuidance("Remove this task, including access to its steps and attachments, for all list members.",
      "check whether this task still exists in its original list."),
  }),
  defineChange({
    ...onTodoTask, ...create, op: "tasks.todo.addStep", path: todoTask + "/checklistItems",
    operationId: "me.todo.lists.tasks.CreateChecklistItems", documentation: "todotask-post-checklistitems",
    fields: ["displayName"],
    label: { en: "Add a To Do step", es: "Agregar un paso de To Do", ja: "To Do ステップを追加" },
    terms: "add checklist step agregar paso チェックリスト追加", description: "Add one named step to a To Do task.",
    example: { ...inTodoTask.example, displayName: "Check quantities" },
    guidance: listGuidance("Add a step to this task.", "check the task’s steps for the new name to avoid a duplicate."),
  }),
  defineChange({
    ...editStep, op: "tasks.todo.renameStep", fields: ["displayName"],
    label: { en: "Rename a To Do step", es: "Cambiar el nombre de un paso de To Do", ja: "To Do ステップ名を変更" },
    terms: "rename checklist step renombrar paso ステップ名", description: "Change a To Do step’s name without changing its check mark.",
    example: { ...inTodoTask.example, stepId: "stepA", displayName: "Confirm quantities" },
    guidance: listGuidance("Rename one step on this task.", "check the step’s name on the original task."),
  }),
  defineChange({
    ...editStep, op: "tasks.todo.checkStep", fields: ["isChecked"],
    label: { en: "Check or uncheck a To Do step", es: "Marcar o desmarcar un paso de To Do", ja: "To Do ステップのチェックを変更" },
    terms: "check uncheck step marcar paso チェック", description: "Set the check mark on one step of the selected To Do task.",
    example: { ...inTodoTask.example, stepId: "stepA", isChecked: true },
    guidance: listGuidance("Change the check mark on this step.", "check the step’s current state on the original task."),
  }),
  defineChange({
    ...onStep, ...remove, op: "tasks.todo.deleteStep",
    operationId: "me.todo.lists.tasks.DeleteChecklistItems", documentation: "checklistitem-delete",
    label: { en: "Delete a To Do step", es: "Eliminar un paso de To Do", ja: "To Do ステップを削除" },
    terms: "delete step eliminar paso ステップ削除", description: "Delete the selected checklist step for everyone on the list.",
    example: { ...inTodoTask.example, stepId: "stepA" },
    guidance: listGuidance("Remove this step from the task for all list members.", "check whether this step still exists."),
  }),
  defineChange({
    ...planner, ...conditional, op: "tasks.planner.renamePlan", path: plan, ids: inPlan.ids, consumes: inPlan.consumes,
    operationId: "planner.UpdatePlans", documentation: "plannerplan-update", fields: ["title"],
    preflight: { path: plan, display: "title", operationId: "planner.GetPlans", documentation: "plannerplan-get" },
    label: { en: "Rename a Planner plan", es: "Cambiar el nombre de un plan de Planner", ja: "Planner のプラン名を変更" },
    terms: "rename plan título del plan プラン名", description: "Change the title of a shared basic Planner plan.",
    example: { ...inPlan.example, title: "Launch" },
    guidance: planGuidance("Rename the selected plan.", "check its current title."),
  }),
  defineChange({
    ...createInPlan, op: "tasks.planner.createTask", path: "/planner/tasks",
    operationId: "planner.CreateTasks", documentation: "planner-post-tasks", fields: ["title"],
    label: { en: "Add a Planner task", es: "Agregar una tarea de Planner", ja: "Planner タスクを追加" },
    terms: "add create task agregar crear tarea タスク追加 作成", description: "Add one task by title to a selected basic Planner plan.",
    example: { ...inPlan.example, title: "Check estimates" },
    guidance: planGuidance("Add one task to this plan without selecting any assignees.",
      "look for the new task title in the selected plan to avoid a duplicate."),
  }),
  defineChange({
    ...createInPlan, op: "tasks.planner.createBucket", path: "/planner/buckets",
    operationId: "planner.CreateBuckets", documentation: "planner-post-buckets", fields: ["name"],
    label: { en: "Add a Planner bucket", es: "Agregar un depósito de Planner", ja: "Planner バケットを追加" },
    terms: "add create bucket board agregar crear depósito tablero バケット追加 作成",
    description: "Add one named bucket to a selected basic Planner plan.",
    example: { ...inPlan.example, name: "Next steps" },
    guidance: planGuidance("Add one bucket to this plan without moving any tasks.",
      "look for the new bucket name in the selected plan to avoid a duplicate."),
  }),
  defineChange({
    ...planner, ...conditional, op: "tasks.planner.renameBucket", path: bucket, ids: inBucket.ids, consumes: inBucket.consumes,
    operationId: "planner.UpdateBuckets", documentation: "plannerbucket-update", fields: ["name"],
    preflight: { path: bucket, display: "name", operationId: "planner.GetBuckets", documentation: "plannerbucket-get" },
    label: { en: "Rename a Planner bucket", es: "Cambiar el nombre de un depósito de Planner", ja: "Planner のバケット名を変更" },
    terms: "rename bucket renombrar depósito バケット名", description: "Change the selected Planner bucket’s name.",
    example: { ...inBucket.example, name: "Next steps" },
    guidance: planGuidance("Rename this bucket on the plan board.", "check its name on the board."),
  }),
  defineChange({
    ...onPlannerTask, ...conditional, op: "tasks.planner.addStep", path: plannerTask + "/details",
    operationId: "planner.tasks.UpdateDetails", documentation: "plannertaskdetails-update", fields: ["title"],
    label: { en: "Add a Planner checklist step", es: "Agregar un paso de lista de comprobación en Planner", ja: "Planner のチェックリストに項目を追加" },
    terms: "add checklist step subtask agregar paso lista de comprobación チェックリスト 項目 追加",
    description: "Add one unchecked step to a selected Planner task’s checklist.",
    example: { ...inPlannerTask.example, title: "Confirm estimates" },
    guidance: planGuidance("Add one unchecked checklist step to this task. Planner may reorder the steps.",
      "check the task’s checklist for the new step to avoid a duplicate."),
  }),
  defineChange({
    ...onPlannerTask, ...conditional, op: "tasks.planner.renameTask",
    operationId: "planner.UpdateTasks", documentation: "plannertask-update", fields: ["title"],
    label: { en: "Rename a Planner task", es: "Cambiar el título de una tarea de Planner", ja: "Planner のタスク名を変更" },
    terms: "rename task title cambiar título タスク名", description: "Change only the selected Planner task’s title.",
    example: { ...inPlannerTask.example, title: "Review proposal" },
    guidance: planGuidance("Change this task’s title.", "check the title on the selected task."),
  }),
  defineChange({
    ...onPlannerTask, ...conditional, op: "tasks.planner.completeTask",
    operationId: "planner.UpdateTasks", documentation: "plannertask-update", fields: [], complete: "percentComplete" as const,
    label: { en: "Complete a Planner task", es: "Completar una tarea de Planner", ja: "Planner のタスクを完了" },
    terms: "mark complete finalizar tarea タスク完了", description: "Set progress on one Planner task to 100%.",
    example: inPlannerTask.example,
    guidance: planGuidance("Mark the task complete for all assignees. A repeating task may generate its next occurrence.",
      "check completion on the original task and look for the next occurrence."),
  }),
  defineChange({
    ...onPlannerTask, ...remove, op: "tasks.planner.deleteTask",
    operationId: "planner.DeleteTasks", documentation: "plannertask-delete",
    label: { en: "Delete a Planner task", es: "Eliminar una tarea de Planner", ja: "Planner のタスクを削除" },
    terms: "delete task eliminar tarea タスク削除", description: "Delete the selected task for everyone in its Planner plan.",
    example: inPlannerTask.example,
    guidance: planGuidance("Remove this task, its assignments and its checklist from the plan.",
      "check whether the task remains in the plan."),
  }),
  defineChange({
    ...onPlannerTask, ...create, version: "beta", op: "tasks.planner.postComment", path: plannerTask + "/messages",
    operationId: "planner.tasks.CreateMessages", documentation: "plannertask-post-messages",
    fields: ["content"], parentField: "parentEntityId",
    label: { en: "Post a Planner comment", es: "Publicar un comentario en Planner", ja: "Planner にコメントを投稿" },
    terms: "post comment message publicar comentario mensaje コメント 投稿",
    description: "Post one plain comment on a shared Planner task. Plan members may receive notifications.",
    example: { ...inPlannerTask.example, content: "I checked the estimates." },
    guidance: {
      consequence: "Post this comment as you on the selected Planner task. People with access to the plan can read it and may receive notifications.",
      changed: "Refresh the task and review its title and the comment before requesting fresh approval.",
      reconcile: "Open the task in Planner and check its comments for your text. Do not post again while the outcome is uncertain.",
    },
  }),
];
