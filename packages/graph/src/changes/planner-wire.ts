import { createHash } from "node:crypto";
import { z } from "zod";
import { changeResult, effectReceipt, receiptRevision } from "../effect-receipt.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "../effects.ts";
import { GraphError } from "../mail.ts";
import { boardRoute } from "../planner-board.ts";
import { referenceExample, referencePattern } from "../references.ts";
import { backoff, type GraphGrant, type MailReader } from "../transport.ts";
import { current, inspectFormat, plainTitle, requireState, summarize, taskKey, update, verifyResult, type Order } from "./planner-state.ts";

const actions = {
  moveBucket: ["bucketColumn", "Reorder a Planner bucket", "Reordenar un depósito de Planner", "Planner のバケットを並べ替え"],
  moveInBucket: ["bucketOrder", "Reorder a Planner task in its bucket", "Reordenar una tarea de Planner en su depósito", "Planner のバケット内でタスクを並べ替え"],
  moveInProgress: ["progressOrder", "Reorder a Planner task in its progress column", "Reordenar una tarea de Planner en su columna de progreso", "Planner の進捗列内でタスクを並べ替え"],
  moveUnassigned: ["assignmentOrder", "Reorder an unassigned Planner task", "Reordenar una tarea de Planner sin asignar", "Planner の未割り当てタスクを並べ替え"],
  checkStep: [undefined, "Check or uncheck a Planner step", "Marcar o desmarcar un paso de Planner", "Planner のチェック項目をオンまたはオフにする"],
} as const;

export type PlannerChangeSpec = { plannerAction: keyof typeof actions };
const scope = "Tasks.ReadWrite";
const version = "v1.0";
const parent = "/planner/tasks/{plannerTask-id}";
const bucket = "/planner/buckets/{plannerBucket-id}";
const bucketIssuer = { kind: "tasks.planner.bucket", global: true, from: ["tasks.planner.buckets"] } as const;
const issuer = { kind: "tasks.planner.task", global: true,
  from: ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"] } as const;
const ref = z.string().regex(referencePattern);
const mark = z.strictObject({ plannerTaskId: ref, stepTitle: plainTitle, isChecked: z.boolean() });
const move = z.strictObject({ plannerTaskId: ref, anchorId: ref, position: z.enum(["before", "after"]) });
const moveBucket = z.strictObject({ plannerBucketId: ref, anchorId: ref, position: z.enum(["before", "after"]) });
const digest = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("base64url");

function route(board?: Order) {
  if (board === "bucketColumn") return { path: bucket, document: "plannerbucket", get: "planner.GetBuckets",
    update: "planner.UpdateBuckets", field: "orderHint" };
  if (board) return boardRoute(board);
  return { path: parent + "/details", document: "plannertaskdetails", get: "planner.tasks.GetDetails",
    update: "planner.tasks.UpdateDetails", field: "checklist" };
}

function wire(path: string, id: string, bearer: string, controller: AbortController, patch?: { tag: string; body: string }) {
  const url = "https://graph.microsoft.com/v1.0" + path.replace(path === bucket ? "{plannerBucket-id}" : "{plannerTask-id}", id);
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (patch) {
    headers.set("Content-Type", "application/json");
    headers.set("If-Match", patch.tag);
    headers.set("Prefer", "return=representation");
  }
  return new Request(url, { method: patch ? "PATCH" : "GET", headers, redirect: "manual", body: patch?.body,
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

export function definePlannerChange(spec: PlannerChangeSpec) {
  const { plannerAction } = spec;
  requireState(Object.keys(spec).length === 1 && Object.hasOwn(actions, plannerAction));
  const [board, en, es, ja] = actions[plannerAction];
  const op = "tasks.planner." + plannerAction;
  const { path, document, update: operationId, field, get } = route(board);
  const column = board === "bucketColumn";
  const slot = column ? "plannerBucket-id" : "plannerTask-id";
  const keyName = column ? "plannerBucketId" : "plannerTaskId";
  const ids = { [slot]: keyName };
  const producer = column ? bucketIssuer : issuer;
  const consumes = { [keyName]: producer };
  const destination = board ? { anchorId: producer } : undefined;
  const schema = column ? moveBucket : board ? move : mark;
  const args = z.toJSONSchema(schema);
  const fields = board ? ["position"] : ["isChecked"];
  const summary = { id: "id", title: "string", planId: "id", "@odata.etag": "string",
    ...(board === "bucketOrder" ? { bucketId: "id" } : board === "progressOrder" ? { percentComplete: "number" } :
      board === "assignmentOrder" ? { assignments: "empty" } : {}) };
  const projection = JSON.stringify({ id: "id", "@odata.etag": "string",
    ...(column && { name: "string", planId: "id" }),
    [field]: board ? "ordinal" : { guid: { title: "string", isChecked: "boolean" } },
    ...(board === "assignmentOrder" && { orderHintsByAssignee: "empty" }) });
  const base = { version, target: "planner", scope, authority: op, paging: "single" } as const;
  const preflights = Object.freeze((board ? [keyName, "anchorId"] : [keyName]).flatMap((key, index) => {
    const lookup = { ...base, role: "preflight", consumer: operationId, effect: "read", method: "GET",
      preconditions: JSON.stringify({ ids: { [slot]: key }, skipSelect: true }) } as const;
    if (column) return [Object.freeze({ ...lookup, id: op + (index ? ".preflight2" : ".preflight"), path,
      operationId: get, documentation: document + "-get", projection })];
    return [
      Object.freeze({ ...lookup, id: op + (index ? ".preflight3" : ".preflight"), path: parent,
        operationId: "planner.GetTasks", documentation: "plannertask-get", projection: JSON.stringify(summary) }),
      Object.freeze({ ...lookup, id: op + (index ? ".preflight4" : ".preflight2"), path,
        operationId: get, documentation: document + "-get", projection }),
    ];
  }));
  const transport = Object.freeze({ ...base, id: op, role: "change" as const, effect: "write" as const, method: "PATCH",
    path, operationId, documentation: document + "-update", projection,
    preconditions: JSON.stringify({ plannerAction, args, ids, consumes, destination, fields, guard: "etag",
      status: 200, prefer: "return=representation", verifyAfter: true, receiptRevision, preflights }) });
  const guidance = Object.freeze({
    consequence: (column ? "Change the relative order of two buckets in one shared plan. No tasks are moved between buckets. Other buckets may fall between them. Only the moved bucket has an atomic version check." :
      board ? "Change the shared board order relative to one task in the same plan and column. Other tasks may fall between them. Only the moved task’s format is protected by If-Match. The other task or column can change concurrently." :
      "Change one existing checklist mark in the shared task. This does not request task completion.") +
      (board === "assignmentOrder" ? " The unassigned order also applies to future assignees without their own ordering." : "") +
      " Plan members can see the change and may receive notifications.",
    reconcile: column ? "Check both buckets on the plan board before requesting another move." :
      board ? "Check both tasks in this board view before requesting another move." :
      "Check the step in Planner before requesting another change.",
    changed: "The target or its context changed. Review the current state before trying again.",
  });
  const limits = digest([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, revision: "1", effect: transport.effect, label: en,
    description: guidance.consequence, scopes: Object.freeze([scope]), limits });
  const example = Object.freeze({ [keyName]: referenceExample, ...(board ?
    { anchorId: referenceExample.replace(/a/g, "c"), position: "before" } : { stepTitle: "Confirm estimates", isChecked: true }) });
  const signature = op + "(" + keyName + ":string," + (board ? "anchorId:string,position:string" :
    "stepTitle:string,isChecked:boolean") + ") -> " + changeResult;
  const operation = Object.freeze({ op, right: op, effect: right.effect, topic: "tasks.planner", source: "Planner",
    label: Object.freeze({ en, es, ja }), terms: [en, es, ja].join(" "), example, args, result: changeResult, signature });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      requireState(grant.rights.some(r => r.id === op && r.effect === "write" && r.revision === right.revision &&
        r.limits === limits && r.scopes.length === 1 && r.scopes[0] === scope));
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const values = parsed.data;
    const refs = { [keyName]: "plannerBucketId" in values ? values.plannerBucketId : values.plannerTaskId };
    const stepTitle = "stepTitle" in values ? values.stepTitle : undefined;
    let prepared = false;

    async function resolve() {
      const proof = await reader.resolveChange(grant, consumes, refs);
      const other = destination && "anchorId" in values ?
        await reader.resolveChange(grant, destination, { anchorId: values.anchorId }) : undefined;
      const resolved = proof.args[keyName];
      const anchorId = other?.args.anchorId;
      taskKey(resolved);
      const id = resolved;
      if (board) {
        taskKey(anchorId);
        requireState(id !== anchorId);
      }
      function recheck() {
        authorize();
        proof.recheck();
        other?.recheck();
      }
      function read(key: string, route: string, token?: string) {
        const start = (bearer: string) => {
          recheck();
          const controller = new AbortController();
          const request = wire(route, key, bearer, controller);
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            const result = await current(await send(request, throttle), key, request.url);
            recheck();
            return result;
          });
        };
        return token === undefined ? grant.dispatch(op, start) : start(token)();
      }
      async function snapshot(key: string, token?: string) {
        const resource = await read(key, column ? bucket : parent, token);
        const task = summarize(board, resource);
        const format = inspectFormat(board, column ? resource : await read(key, path, token), stepTitle);
        return { task, format };
      }
      async function inspect(token?: string) {
        const target = await snapshot(id, token);
        const anchor = typeof anchorId === "string" ? await snapshot(anchorId, token) : undefined;
        recheck();
        return { target, anchor };
      }
      const before = await inspect();
      const body = JSON.stringify(update(before.target, before.anchor, board, values));
      const review: EffectReview = {
        title: en, target: digest((column ? "/planner/buckets/" : "/planner/tasks/") + id), expiresAt: Math.min(proof.expiresAt, other?.expiresAt ?? Infinity),
        fields: [
          { label: "Plan fingerprint", value: digest(before.target.task.planId).slice(0, 12) },
          { label: column ? "Bucket" : "Task", value: before.target.task.title },
          { label: "Item version", value: digest(before.target).slice(0, 12) },
          ...(board === "progressOrder" ? [{ label: "Progress column", value: String(before.target.task.column) }] : []),
          ...(board === "bucketOrder" ? [{ label: "Bucket fingerprint", value: digest(before.target.task.column).slice(0, 12) }] : []),
          ...(before.anchor && "position" in values ? [
            { label: "Relative to", value: before.anchor.task.title },
            { label: "Anchor version", value: digest(before.anchor).slice(0, 12) },
            { label: "Current position", value: values.position === "before" ? "after" : "before" },
            { label: "New position", value: values.position },
          ] : "isChecked" in values ? [
            { label: "Checklist step", value: values.stepTitle }, { label: "Current isChecked", value: String(before.target.format.step?.isChecked) },
            { label: "New isChecked", value: String(values.isChecked) },
          ] : []),
          { label: "Shared impact", value: guidance.consequence },
        ],
        preconditions: { snapshot: digest(before), change: digest(body), operationId },
      };
      return { id, inspect, before, body, review, recheck, json: JSON.stringify(review) };
    }

    let state: Awaited<ReturnType<typeof resolve>> | undefined;
    async function review() {
      authorize();
      requireState(!prepared);
      state = undefined;
      state = await resolve();
      return structuredClone(state.review);
    }

    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      requireState(!prepared && step && step.json === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      const request = wire(path, step.id, bearer, controller, { tag: step.before.target.format.tag, body: step.body });
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        const fresh = await step.inspect(bearer);
        if (digest(fresh) !== digest(step.before)) return { status: "Rejected", conflict: true };
        step.recheck();
        try {
          const response = await send(request, throttle);
          const receipt = await effectReceipt(response, request.url, 200);
          if (receipt) return receipt;
          const saved = await current(response, step.id, request.url);
          if (column) {
            const bucket = summarize(board, saved);
            requireState(bucket.planId === fresh.target.task.planId && bucket.title === fresh.target.task.title);
          }
          const result = inspectFormat(board, saved, stepTitle);
          verifyResult(fresh.target.format, result, fresh.anchor, values);
          // The anchor and parent tasks have no atomic guard. A successful PATCH
          // alone cannot prove their relative order or a stable column.
          const after = await step.inspect(bearer);
          const { task, format } = after.target;
          requireState(digest(after.anchor ?? null) === digest(fresh.anchor ?? null) &&
            digest(format) === digest(result) && task.planId === fresh.target.task.planId &&
            task.column === fresh.target.task.column && task.title === fresh.target.task.title);
          step.recheck();
          return { status: "Completed" };
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: op, args: structuredClone(values), lock: digest([column ? bucket : parent, refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan,
    requiresProof: true, requiresRights: Object.freeze<string[]>([]) });
}
