import { changeResult, effectReceipt, receiptRevision } from "./effect-receipt.ts";
import { createHash } from "node:crypto";
import { z } from "zod";
import { defineRead, type ReadSpec } from "./contracts.ts";
import type { EffectGuidance, EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { definePlannerChange, type PlannerChangeSpec } from "./changes/planner-wire.ts";
import { defineExcelChange, type ExcelChangeSpec } from "./change-excel.ts";
import { defineCalendarChange, type CalendarChangeSpec } from "./change-calendar.ts";
import { defineMeetingChange, type MeetingChangeSpec } from "./change-meetings.ts";
import { defineDocumentChange, type DocumentChangeSpec } from "./changes/documents-wire.ts";
import { defineOneNoteChange, type OneNoteChangeSpec } from "./change-onenote.ts";
import { defineSharePointChange, type SharePointChangeSpec } from "./change-sharepoint.ts";
import { defineTeamsChange, type TeamsChangeSpec } from "./change-teams.ts";
import { compileMailAction, type MailActionSpec } from "./mail-action.ts";
import { GraphError, id, object } from "./mail.ts";
import { checkPeople, contactName } from "./change-people.ts";
import { checkMail, checkMailState, mailInputs } from "./change-mail.ts";
import { fieldName, type Fields } from "./projection.ts";
import { referenceExample, referencePattern, validateConsumers, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const text = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cs}]+$/u);
const comment = z.string().min(1).max(1024).regex(/^(?:[\p{L}\p{M}\p{N} ,!?'’()—-]|\.(?= |$))+$/u)
  .refine(value => /[\p{L}\p{N}]/u.test(value) && !/\p{Default_Ignorable_Code_Point}/u.test(value));
const inputs = {
  content: comment, givenName: contactName, surname: contactName,
  ...mailInputs, subject: text,
  title: text, displayName: text, name: text, isChecked: z.boolean(),
  importance: z.enum(["low", "normal", "high"]),
};
type Key = keyof typeof inputs;
type Pin = Pick<ReadSpec, "path" | "operationId" | "documentation">;
export type ChangeSpec = Pick<ReadSpec, "op" | "topic" | "source" | "label" | "description" | "terms" |
  "revision" | "scope" | "target" | "version" | "example"> & Pin & {
    ids: Readonly<Record<string, string>>;
    consumes: Consumes;
    guidance: EffectGuidance;
  } & (
    | { method: "POST"; status: 201; guard: "create"; fields: readonly Key[]; preflight?: never }
    | ({ preflight: Pin & { display: "title" | "displayName" | "name" | "subject"; scope?: string; skipSelect?: true } } & (
    | { method: "PATCH"; status: 200 | 204; guard: "etag" | "reread"; fields: readonly Key[]; complete?: "status" | "percentComplete" }
    | { method: "POST"; status: 201; guard: "reread"; fields: readonly Key[]; parentField?: "parentFolderId" | "parentEntityId" | "planId" }
    | { method: "DELETE"; status: 204; guard: "etag"; fields: readonly [] }
  )));

function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function scalar(key: Key) {
  if (key === "categories") return ["string"] as const;
  if (key === "flag") return { flagStatus: "string" } as const;
  return key === "isChecked" || key === "isEnabled" ? "boolean" : "string";
}

// Only reviewed, compiled descriptors reach the registry. No request can supply a route or schema.
function compileChange(descriptor: ChangeSpec) {
  const spec = structuredClone(descriptor);
  const { op, revision, scope, target, version, path, method, fields, ids, consumes, preflight, guard,
    status, operationId, documentation, topic, source, terms, label, description } = spec;
  const guidance = Object.freeze(spec.guidance);
  const people = /^\/me\/contact(?:Folders|s)(?:\/|$)/i.test(path) || op.startsWith("people.") ||
    scope.startsWith("Contacts.") || fields.some(key => key === "givenName" || key === "surname");
  if (people) checkPeople(spec);
  else if (op === "tasks.todo.createList" || path === "/me/todo/lists") {
    check(op === "tasks.todo.createList" && target === "me" && path === "/me/todo/lists" &&
      operationId === "me.todo.CreateLists" && documentation === "todo-post-lists" && version === "v1.0" &&
      method === "POST" && status === 201 && guard === "create" && scope === "Tasks.ReadWrite" &&
      !preflight && fields.join() === "displayName" && !Object.keys(ids).length && !Object.keys(consumes).length);
  } else checkMail(spec);
  const partial = op === "mail.messages.organize";
  const parentField = "parentField" in spec ? spec.parentField : undefined;
  const inPlan = parentField === "planId";
  const bucket = op === "tasks.planner.createBucket";
  const bucketBody = bucket ? { orderHint: " !" } : undefined;
  if (inPlan || bucket || op === "tasks.planner.createTask" || path === "/planner/tasks" || path === "/planner/buckets") {
    const plan = consumes.plannerPlanId;
    check(inPlan && version === "v1.0" && method === "POST" && guard === "reread" && status === 201 &&
      scope === "Tasks.ReadWrite" && ids["plannerPlan-id"] === "plannerPlanId" &&
      plan?.kind === "tasks.planner.plan" && !plan.global && plan.from.length === 1 && plan.from[0] === "tasks.planner.plans" &&
      preflight.path === "/planner/plans/{plannerPlan-id}" && preflight.display === "title" &&
      preflight.operationId === "planner.GetPlans" && preflight.documentation === "plannerplan-get" &&
      (bucket ? path === "/planner/buckets" && operationId === "planner.CreateBuckets" &&
          documentation === "planner-post-buckets" && fields.join() === "name" :
        op === "tasks.planner.createTask" && path === "/planner/tasks" && operationId === "planner.CreateTasks" &&
          documentation === "planner-post-tasks" && fields.join() === "title"));
  }
  const addStep = op === "tasks.planner.addStep";
  if (addStep || operationId === "planner.tasks.UpdateDetails" || path === "/planner/tasks/{plannerTask-id}/details") {
    const task = consumes.plannerTaskId;
    check(addStep && method === "PATCH" && status === 204 && guard === "etag" && scope === "Tasks.ReadWrite" &&
      version === "v1.0" && operationId === "planner.tasks.UpdateDetails" && documentation === "plannertaskdetails-update" &&
      path === "/planner/tasks/{plannerTask-id}/details" && preflight.path === "/planner/tasks/{plannerTask-id}" &&
      preflight.operationId === "planner.GetTasks" && preflight.documentation === "plannertask-get" && preflight.display === "title" &&
      fields.join() === "title" && ids["plannerTask-id"] === "plannerTaskId" && task?.kind === "tasks.planner.task" &&
      task.global && task.from.every(id => ["tasks.planner.assigned", "tasks.planner.myDay",
        "tasks.planner.planTasks", "tasks.planner.bucketTasks"].includes(id)));
  }
  const checklist = addStep ? { key: "randomUUID", "@odata.type": "microsoft.graph.plannerChecklistItem", isChecked: false } : undefined;
  const postComment = op === "tasks.planner.postComment";
  if (postComment || fields.some(key => key === "content") || parentField === "parentEntityId" ||
      path === "/planner/tasks/{plannerTask-id}/messages") {
    check(postComment && method === "POST" && version === "beta" && scope === "Tasks.ReadWrite" &&
      path === "/planner/tasks/{plannerTask-id}/messages" && operationId === "planner.tasks.CreateMessages" &&
      documentation === "plannertask-post-messages" && parentField === "parentEntityId" && fields.join() === "content" &&
      preflight?.operationId === "planner.GetTasks" && preflight.documentation === "plannertask-get" &&
      preflight.display === "title" && ids["plannerTask-id"] === "plannerTaskId" &&
      consumes.plannerTaskId?.kind === "tasks.planner.task" && consumes.plannerTaskId.global);
  }
  check([guidance.changed, guidance.reconcile, guidance.consequence].every(value => value.trim()));
  check(["me", "planner", "teams", "drives", "sites", "groups"].includes(target) &&
    /^[\w.-]+$/.test(documentation) && operationId.trim() && operationId !== preflight?.operationId);
  const suffix = preflight ? path.slice(preflight.path.length) : "";
  if (preflight) {
    check(/\/\{[\w-]+\}$/.test(preflight.path) && ["title", "displayName", "name", "subject"].includes(preflight.display));
    check(method === "POST" ? (inPlan || path.startsWith(preflight.path) && /^\/[A-Za-z]+$/.test(suffix)) &&
      status === 201 && guard === "reread" : (addStep || path === preflight.path) && (
      method === "DELETE" ? status === 204 && guard === "etag" :
        method === "PATCH" && (status === 200 || status === 204) && (guard === "reread" || guard === "etag")));
  }
  const complete = "complete" in spec ? spec.complete : undefined;
  if (complete !== undefined) {
    check(method === "PATCH" && preflight.display === "title" && scope === "Tasks.ReadWrite" &&
      (complete === "status" ? operationId === "me.todo.lists.UpdateTasks" && path === "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}" :
        complete === "percentComplete" && operationId === "planner.UpdateTasks" && path === "/planner/tasks/{plannerTask-id}"));
  }
  const fixed = complete ? { [complete]: complete === "status" ? "completed" : 100 } : undefined;
  check((method === "DELETE" || !!fixed) === (fields.length === 0) && new Set(fields).size === fields.length);
  const keys = Object.values(ids);
  if (preflight) validateConsumers(consumes, keys);
  check(!preflight || preflight.path.split("{").length === keys.length + 1 && keys.length === Object.keys(consumes).length && new Set(keys).size === keys.length &&
    keys.every(key => Object.hasOwn(consumes, key) && key !== complete && !Object.hasOwn(inputs, key)));
  const projected: Record<string, Fields[string]> = { id: "id" };
  if (preflight) projected[preflight.display] = preflight.display === "subject" ? { nullable: "string" } : "string";
  const shape: Record<string, z.ZodType> = {};
  const example = { ...spec.example };
  const params: string[] = [];
  for (const key of keys) {
    check(fieldName(key));
    shape[key] = z.string().regex(referencePattern).describe("Reference from " + consumes[key]?.from.join(" or "));
    example[key] = referenceExample;
    params.push(key + ":string");
  }
  for (const key of fields) {
    check(Object.hasOwn(inputs, key));
    shape[key] = people ? contactName
      : addStep ? text.regex(/[^\s\p{Default_Ignorable_Code_Point}]/u).regex(/^[^\p{Cf}\p{Zl}\p{Zp}]+$/u) : partial ? inputs[key].optional() : inputs[key];
    const type = key === "categories" ? "string[]" : key === "flag" ? "{flagStatus:string}" : key === "isEnabled" ? "false" : scalar(key);
    params.push(key + (partial ? "?:" : ":") + type);
    if (method === "PATCH" && key !== "subject") projected[key] = scalar(key);
  }
  if (complete) projected[complete] = complete === "status" ? "string" : "number";
  const ruleGuard = op === "mail.rules.disable" ? { isReadOnly: false, hasError: false } : undefined;
  if (ruleGuard) Object.assign(projected, { isReadOnly: "boolean", hasError: "boolean" });
  const schema = z.strictObject(shape);
  check(schema.safeParse(example).success && (!partial || fields.some(key => key in example)));
  const read = preflight && defineRead({
    op, revision, scope: preflight.scope ?? scope, target, version, topic, source, terms, label, description,
    method: "GET", effect: "read", paging: "single", ids, consumes, fields: projected,
    path: preflight.path, operationId: preflight.operationId, documentation: preflight.documentation,
    ...(people && version === "beta" && { customContactFolder: true }),
    skipSelect: preflight.skipSelect, args: Object.fromEntries(keys.map(key => [key, "id"])),
    example: Object.fromEntries(keys.map(key => [key, spec.example[key]])),
  });
  const preflights = Object.freeze(read ? [Object.freeze({ ...read.transport, id: op + ".preflight",
    role: "preflight" as const, consumer: operationId }), ...(addStep ? [Object.freeze({
      id: op + ".details", role: "preflight" as const, consumer: operationId, version, method: "GET",
      path, operationId: "planner.tasks.GetDetails", documentation: "plannertaskdetails-get",
      scope, target, authority: op, effect: "read", paging: "single",
      projection: JSON.stringify({ id: "id", checklist: "guidKeys", "@odata.etag": "string" }),
      preconditions: JSON.stringify({ ids, skipSelect: true }),
    })] : [])] : []);
  const args = { ...z.toJSONSchema(schema), ...(partial && { anyOf: fields.map(key => ({ required: [key] })) }) };
  const transport = Object.freeze({
    id: op, version, method, path, operationId, documentation, scope, target, effect: "write" as const, authority: op,
    role: "change" as const, paging: "single", projection: JSON.stringify(status === 204 ? {} :
      { id: "id", ...(parentField && { [parentField]: "id" }), ...(postComment && { mentions: [] }), ...Object.fromEntries(fields.map(key => [key, scalar(key)])), ...(complete && { [complete]: projected[complete] }) }),
    preconditions: JSON.stringify({ args, ids, consumes, fields, ruleGuard, checklist, fixed: bucketBody ?? fixed,
      parentField, planIdFrom: inPlan ? "plannerPlanId" : undefined, guard, status, receiptRevision, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const right = Object.freeze({ id: op, revision, effect: transport.effect, label: label.en,
    description, scopes: Object.freeze([scope]), limits });
  const result = changeResult;
  const operation = Object.freeze({ op, right: op, effect: right.effect, topic, source, label: Object.freeze(label),
    terms, example, args, result, signature: op + "(" + params.join(",") + ") -> " + result });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      check(grant.rights.some(r => r.id === op && r.revision === revision && r.effect === right.effect &&
        r.limits === limits && r.scopes.length === 1 && r.scopes[0] === scope));
    }
    authorize();
    if (!object(input)) throw new GraphError("invalid_arguments");
    const parsed = schema.safeParse(input);
    if (!parsed.success || partial && !fields.some(key => parsed.data[key] !== undefined)) throw new GraphError("invalid_arguments");
    const refs = Object.fromEntries(keys.map(key => [key, parsed.data[key]]));
    const body = fixed ?? Object.fromEntries(fields.filter(key => parsed.data[key] !== undefined).map(key => [key, parsed.data[key]]));
    let prepared = false;
    let state: { json: string; url: URL; payload: string; existing?: string[]; tag?: string; currentId: unknown; recheck(): void } | undefined;

    async function inspect() {
      if (!read) {
        const url = new URL("https://graph.microsoft.com/" + version + path);
        return { url, proof: { args: refs, expiresAt: undefined, recheck: authorize }, current: { id: undefined }, tag: undefined };
      }
      const proof = await reader.resolveChange(grant, consumes, refs);
      const step = read.plan(proof.args);
      const get = (url: URL) => grant.dispatch(op, bearer => {
        authorize();
        proof.recheck();
        const controller = new AbortController();
        const wire = request(url, controller, bearer, "GET");
        return reader.prepareMail(grant, controller, async throttle => {
          authorize();
          proof.recheck();
          const response = await send(wire, throttle);
          const data = await graphObject(response, 200);
          check(!Object.hasOwn(data, "@odata.nextLink"));
          authorize();
          proof.recheck();
          return { data, header: response.headers.get("etag") };
        });
      });
      const { data, header } = await get(step.url);
      const current = step.project(data);
      if (people) check(contactName.safeParse(current.displayName).success);
      else checkMailState(path, data, body);
      if (ruleGuard) {
        check(current.isReadOnly === false && current.hasError === false);
        delete current.isReadOnly;
        delete current.hasError;
      }
      if (postComment || inPlan || addStep) check(text.safeParse(current.title).success && String(current.title).trim());
      if (complete) {
        const before = current[complete];
        check(text.safeParse(current.title).success && String(current.title).trim() &&
          (complete === "status" ? typeof before === "string" && ["notStarted", "inProgress", "waitingOnOthers", "deferred"].includes(before) :
            z.int().min(0).max(99).safeParse(before).success));
      }
      const url = new URL(step.url);
      url.search = "";
      const parentTag = versionTag(data, header, guard === "etag" && !addStep);
      if (!addStep) return { url, proof, current, tag: parentTag };
      const details = await get(new URL(url.href + "/details"));
      const list = details.data.checklist;
      check(details.data.id === current.id && object(list) &&
        Object.entries(list).every(([key, item]) => z.guid().safeParse(key).success && object(item)));
      const existing = Object.keys(list).map(key => key.toLowerCase()).sort();
      check(new Set(existing).size === existing.length);
      const tag = versionTag(details.data, details.header, true);
      return { url, proof, current, tag, parentTag, existing };
    }

    async function review(): Promise<EffectReview> {
      authorize();
      check(!prepared);
      state = undefined;
      const { url, proof, current, tag, parentTag, existing } = await inspect();
      authorize();
      proof.recheck();
      const target = digest(url.pathname.slice(version.length + 1));
      if (addStep) url.pathname += "/details";
      else if (inPlan) url.pathname = "/" + version + path;
      else if (method === "POST") url.pathname += suffix;
      const payload = inPlan ? { planId: current.id, ...body, ...bucketBody } : body;
      const review = {
        title: label.en, target, expiresAt: proof.expiresAt,
        fields: [
          ...(!read ? [{ label: "Destination", value: path }] : []),
          ...keys.map(key => ({ label: key, value: String(proof.args[key]) })),
          ...Object.entries(current).filter(([key]) => key !== "id")
            .map(([key, value]) => ({ label: "Current " + key, value: JSON.stringify(value) })),
          ...Object.entries(body).map(([key, value]) => ({ label: addStep ? "New checklist title" : "New " + key, value: JSON.stringify(value) })),
          ...(addStep ? [{ label: "New isChecked", value: "false" }] : []),
          ...(bucketBody ? [{ label: "New orderHint", value: JSON.stringify(bucketBody.orderHint) }] : []),
          ...(guard === "reread" ? [{ label: "Concurrency", value:
            "A simultaneous change after the final check may be lost. There is no atomic version check." }] : []),
        ],
        preconditions: { ids: proof.args, current, tag, body: payload, version, operationId,
          ...(existing && { parentTag, checklist, keysDigest: digest(existing) }) },
      };
      state = { json: JSON.stringify(review), url, existing, payload: JSON.stringify(payload), tag, currentId: current.id, recheck: proof.recheck };
      return structuredClone(review);
    }

    function prepare(approved: EffectReview, bearer: string) {
      authorize();
      const step = state;
      state = undefined;
      check(!prepared && step && step.json === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      let payload = method === "DELETE" ? undefined : step.payload;
      if (checklist) {
        // The server assigns the key once, after matching the approved step and the latest details version.
        const key = crypto.randomUUID();
        check(step.existing && !step.existing.includes(key.toLowerCase()));
        payload = JSON.stringify({ checklist: { [key]: {
          "@odata.type": checklist["@odata.type"], title: body.title, isChecked: checklist.isChecked,
        } } });
      }
      const wire = request(step.url, controller, bearer, method, payload, guard === "etag" ? step.tag : undefined);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        authorize();
        step.recheck();
        try {
          const response = await send(wire, throttle);
          const receipt = await effectReceipt(response, wire.url, status);
          if (receipt) return receipt;
          const data = await graphObject(response, status);
          if (!Object.hasOwn(data, "@odata.nextLink") && typeof data.id === "string" && id.test(data.id) &&
              (method === "POST" ? data.id !== step.currentId : data.id === step.currentId) &&
              (!parentField || data[parentField] === step.currentId) &&
              (!postComment || Array.isArray(data.mentions) && data.mentions.length === 0) &&
              Object.entries(body).every(([key, value]) => JSON.stringify(data[key]) === JSON.stringify(value))) return { status: "Completed" };
        } catch {
          // A lost or unreadable response cannot disprove a committed change.
        }
        return { status: "Unknown" };
      });
    }

    return { right: op, args: structuredClone(parsed.data), lock: digest([path, refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan,
    requiresProof: guard !== "create", requiresRights: Object.freeze<string[]>([]) });
}

export function defineChange(descriptor: ChangeSpec | MailActionSpec | TeamsChangeSpec | CalendarChangeSpec | MeetingChangeSpec | DocumentChangeSpec | OneNoteChangeSpec | SharePointChangeSpec | ExcelChangeSpec | PlannerChangeSpec) {
  const contract = "plannerAction" in descriptor ? definePlannerChange(descriptor) :
    "excelAction" in descriptor ? defineExcelChange(descriptor) :
    "calendarAction" in descriptor ? defineCalendarChange(descriptor) :
    "meetingAction" in descriptor ? defineMeetingChange(descriptor) :
    "documentAction" in descriptor ? defineDocumentChange(descriptor) :
    "notesAction" in descriptor ? defineOneNoteChange(descriptor) :
    "sharepointAction" in descriptor ? defineSharePointChange(descriptor) :
    "teamsAction" in descriptor ? defineTeamsChange(descriptor) :
    "mailAction" in descriptor ? compileMailAction(descriptor) : compileChange(descriptor);
  const { right, operation, transport, guidance } = contract;
  check(transport.authority === operation.op && operation.op === right.id && operation.right === right.id &&
    transport.id === right.id && operation.effect === right.effect && transport.effect === right.effect &&
    right.limits === digest([1, transport, guidance, operation.label.en]));
  check([contract, right, right.scopes, operation, operation.label, transport, guidance, contract.requiresRights,
    contract.preflights, ...contract.preflights].every(Object.isFrozen));
  const { consumes = {}, destination = {}, requiresRights = [] } = JSON.parse(transport.preconditions);
  check(JSON.stringify(requiresRights) === JSON.stringify(contract.requiresRights));
  // Require one selected producer for every protected input, including the destination of a forward.
  const producers = [...Object.values(consumes), ...Object.values(destination)].map(rule => {
    check(object(rule) && Array.isArray(rule.from) && rule.from.length);
    return Object.freeze(rule.from.map((id: unknown) => {
      check(typeof id === "string" && id);
      return id;
    }));
  });
  // Planner moves resolve two distinct handles. The identical issuer choice
  // appears once in consent, while both bindings stay in the transport digest.
  if ("plannerAction" in descriptor && "anchorId" in destination) {
    check(producers.length === 2 && JSON.stringify(producers[0]) === JSON.stringify(producers[1]));
    producers.pop();
  }
  const baseline = right.id === "mail.createReplyAll" || right.id === "mail.createForward";
  const reference = JSON.parse(transport.preconditions).mailReference;
  if (baseline) {
    check("mailAction" in descriptor && descriptor.mailAction === right.id && !producers.length &&
      JSON.stringify(requiresRights) === '["mail.read"]' &&
      JSON.stringify(reference) === '{"arg":"id","kind":"message","thread":true,"revision":"2"}');
  } else check(reference === undefined);
  check(contract.requiresProof === (baseline || producers.length > 0));
  const authority = Object.freeze({ ...right,
    ...(producers.length && { requiresAny: Object.freeze(producers) }),
    ...(contract.requiresRights.length && { requiresRights: contract.requiresRights }),
  });
  const trusted = Object.freeze({ ...contract, right: authority });
  contracts.add(trusted);
  return trusted;
}

function versionTag(data: Record<string, unknown>, header: string | null, required: boolean) {
  const tag = data["@odata.etag"] ?? header;
  if (!required && tag === null) return;
  check(typeof tag === "string" && /^(W\/)?"[!#-~]{1,512}"$/.test(tag) && (header === null || header === tag));
  return tag;
}

function request(url: URL, controller: AbortController, bearer: string, method: string, body?: string, tag?: string) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (body) headers.set("Content-Type", "application/json");
  if (tag) headers.set("If-Match", tag);
  return new Request(url, { method, body, headers, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

async function send(wire: Request, throttle: (wait: number) => void) {
  const response = await fetch(wire);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

export type ChangeContract = ReturnType<typeof defineChange>;
const contracts = new WeakSet<object>();

export function isChangeContract(value: unknown): value is ChangeContract {
  return object(value) && contracts.has(value);
}
