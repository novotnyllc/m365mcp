import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

export const boards = ["bucketOrder", "progressOrder", "assignmentOrder"] as const;
export type Board = typeof boards[number];

export function boardRoute(board: Board) {
  const view = board === "bucketOrder" ? "Bucket" : board === "progressOrder" ? "Progress" : "AssignedTo";
  const format = view + "TaskBoardFormat";
  return {
    path: "/planner/tasks/{plannerTask-id}/" + format.charAt(0).toLowerCase() + format.slice(1),
    document: "planner" + view.toLowerCase() + "taskboardtaskformat",
    get: "planner.tasks.Get" + format, update: "planner.tasks.Update" + format,
    field: board === "assignmentOrder" ? "unassignedOrderHint" : "orderHint",
  };
}

// Planner compares printable ASCII in ordinal order. Keep these provider values private.
export function validOrder(value: unknown): value is string {
  return typeof value === "string" && /^[ -~]{1,256}$/.test(value);
}

export function boardStatus(board: Board, row: Record<string, unknown>) {
  const hint = row[boardRoute(board).field];
  if (hint !== null && !validOrder(hint)) throw new GraphError("provider_error");
  if (board !== "assignmentOrder") return { hasOrder: hint !== null };
  const hints = row.orderHintsByAssignee;
  if (!object(hints)) throw new GraphError("provider_error");
  const users = new Set<string>();
  for (const [key, value] of Object.entries(hints)) {
    const user = key.toLowerCase();
    if (!identifiers.guid.safeParse(user).success || users.has(user) || users.size >= 100 ||
        !validOrder(value)) throw new GraphError("provider_error");
    users.add(user);
  }
  return { hasUnassignedOrder: hint !== null, assigneeOrderCount: users.size };
}
