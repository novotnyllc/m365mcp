import { z } from "zod";
import { GraphError, object } from "../mail.ts";
import { boardRoute, boardStatus, validOrder, type Board } from "../planner-board.ts";
import { graphObject } from "../transport.ts";

export const plainTitle = z.string().min(1).max(255).regex(/^[\p{L}\p{M}\p{N} ,!?'’()—-]+$/u)
  .refine(s => s.trim() === s && s.normalize() === s && /[\p{L}\p{N}]/u.test(s) && !/\p{Default_Ignorable_Code_Point}/u.test(s));

export function requireState(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

export function taskKey(id: unknown): asserts id is string {
  requireState(typeof id === "string" && /^[A-Za-z0-9_-]{28}$/.test(id));
}

export async function current(response: Response, id: string, url: string) {
  requireState(!response.url || response.url === url);
  const data = await graphObject(response, 200);
  const header = response.headers.get("etag");
  const tag = data["@odata.etag"] ?? header;
  requireState(data.id === id && !Object.hasOwn(data, "@odata.nextLink") &&
    !Object.hasOwn(data, "@removed") && !Object.hasOwn(data, "error") &&
    typeof tag === "string" && /^(W\/)?"[!#-~]{1,512}"$/.test(tag) && (header === null || header === tag));
  return { data, tag };
}

type Current = Awaited<ReturnType<typeof current>>;
type Row = Record<string, unknown>;

export type Order = Board | "bucketColumn";

function column(board: Order | undefined, task: Row) {
  if (board === "bucketOrder") {
    taskKey(task.bucketId);
    return task.bucketId;
  }
  if (board === "progressOrder") {
    const n = task.percentComplete;
    requireState(typeof n === "number" && Number.isInteger(n) && n >= 0 && n <= 100);
    return n === 0 ? "not started" : n === 100 ? "completed" : "in progress";
  }
  if (board === "assignmentOrder") {
    requireState(object(task.assignments) && !Object.keys(task.assignments).length);
    return "unassigned";
  }
}

export function summarize(board: Order | undefined, { data, tag }: Current) {
  const { id, planId } = data;
  const title = board === "bucketColumn" ? data.name : data.title;
  taskKey(planId);
  requireState(typeof title === "string" && plainTitle.safeParse(title).success);
  return { id, title, planId, tag, column: column(board, data) };
}

function folded(title: string) {
  return title.normalize("NFKC").toUpperCase().replace(/ +/g, " ");
}

// Only the matching, uniquely named existing key is eligible. Keep the whole
// bounded checklist snapshot so an unexpected addition or deletion fails proof.
function checklist(row: Row, stepTitle: string) {
  requireState(object(row.checklist));
  const keys = Object.keys(row.checklist).sort();
  requireState(keys.length > 0 && keys.length <= 20 && new Set(keys.map(k => k.toLowerCase())).size === keys.length);
  const steps = keys.map(key => {
    const entry = (row.checklist as Row)[key];
    requireState(z.guid().safeParse(key).success && object(entry) && typeof entry.title === "string" &&
      plainTitle.safeParse(entry.title).success && typeof entry.isChecked === "boolean");
    return { key, title: entry.title, isChecked: entry.isChecked };
  });
  const selected = steps.filter(s => folded(s.title) === folded(stepTitle));
  const [step] = selected;
  requireState(selected.length === 1 && step && step.title === stepTitle);
  return { step, steps };
}

export function inspectFormat(board: Order | undefined, { data, tag }: Current, stepTitle?: string) {
  if (board === "bucketColumn") {
    requireState(validOrder(data.orderHint));
    return { tag, order: data.orderHint, step: undefined, steps: undefined };
  }
  if (board) {
    const summary = boardStatus(board, data);
    const order = data[boardRoute(board).field];
    requireState(validOrder(order) && (board !== "assignmentOrder" || summary.assigneeOrderCount === 0));
    return { tag, order, step: undefined, steps: undefined };
  }
  requireState(stepTitle);
  return { tag, ...checklist(data, stepTitle) };
}

export type Format = ReturnType<typeof inspectFormat>;
export type Snapshot = { task: ReturnType<typeof summarize>; format: Format };
export type Move = { position: "before" | "after"; anchorId: string };
export type Mark = { stepTitle: string; isChecked: boolean };

export function update(target: Snapshot, anchor: Snapshot | undefined, board: Order | undefined, args: Move | Mark) {
  const { task, format } = target;
  if ("position" in args) {
    requireState(board && anchor && task.id !== anchor.task.id && task.planId === anchor.task.planId &&
      task.column === anchor.task.column && folded(task.title) !== folded(anchor.task.title));
    const hint = anchor.format.order;
    const before = args.position === "before";
    requireState(hint && format.order && (before ? format.order > hint : format.order < hint));
    // A one-sided interval asks for relative order, never immediate adjacency.
    return { [board === "bucketColumn" ? "orderHint" : boardRoute(board).field]: before ? " " + hint + "!" : hint + " !" };
  }
  requireState(!board && !anchor && format.step && format.step.isChecked !== args.isChecked);
  return { checklist: { [format.step.key]: {
    "@odata.type": "microsoft.graph.plannerChecklistItem", isChecked: args.isChecked,
  } } };
}

export function verifyResult(prior: Format, next: Format, anchor: Snapshot | undefined, args: Move | Mark) {
  requireState(next.tag !== prior.tag);
  if ("position" in args) {
    const hint = anchor?.format.order;
    requireState(hint && next.order && next.order !== (" " + hint + "!") && next.order !== hint + " !" &&
      (args.position === "before" ? next.order < hint : next.order > hint));
  } else {
    const expected = prior.steps?.map(step => step.key === prior.step?.key ? { ...step, isChecked: args.isChecked } : step);
    requireState(expected && JSON.stringify(next.steps) === JSON.stringify(expected));
  }
}
