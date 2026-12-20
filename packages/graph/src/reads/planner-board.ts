import { defineRead } from "../contracts.ts";
import { boards, boardRoute } from "../planner-board.ts";
import { taskFields } from "../task-data.ts";
import { bindings } from "./tasks.ts";

const labels = {
  bucketOrder: { en: "Check Planner bucket view order", es: "Ver el orden de la vista por depósitos de Planner", ja: "Planner のバケット別表示の順序を確認" },
  progressOrder: { en: "Check Planner progress view order", es: "Ver el orden de la vista por progreso de Planner", ja: "Planner の進捗別表示の順序を確認" },
  assignmentOrder: { en: "Check Planner assignment view order", es: "Ver el orden de la vista por asignación de Planner", ja: "Planner の担当者別表示の順序を確認" },
};

export const boardReads = Object.freeze(boards.map(taskData => {
  const route = boardRoute(taskData);
  return defineRead({
    ...bindings.inPlannerTask, version: "v1.0", revision: "1", source: "Planner", topic: "tasks.planner",
    method: "GET", scope: "Tasks.Read", target: "planner", effect: "read", paging: "single",
    op: "tasks.planner." + taskData, operationId: route.get, documentation: route.document + "-get",
    path: route.path, skipSelect: true, matchArgs: { id: "plannerTaskId" }, taskData, fields: taskFields(taskData),
    label: labels[taskData], terms: "Planner task board order orden tablero タスク ボード 順序",
    description: taskData === "assignmentOrder"
      ? "Check whether this task has an unassigned order and count its assignee overrides without returning identities."
      : "Check whether this task has an order in the selected view. This does not determine its rank.",
  });
}));
