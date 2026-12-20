import { createHash } from "node:crypto";
import { z } from "zod";
import { defineRead, type ReadSpec } from "./contracts.ts";
import type { EffectGuidance, EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, id, object } from "./mail.ts";
import { fieldName } from "./projection.ts";
import { referenceExample, referencePattern, validateConsumers, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const text = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cs}]+$/u);
const inputs = {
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
    preflight: Pin & { display: "title" | "displayName" | "name"; skipSelect?: true };
  } & (
    | { method: "PATCH"; status: 200 | 204; guard: "etag" | "reread"; fields: readonly Key[]; complete?: "status" | "percentComplete" }
    | { method: "POST"; status: 201; guard: "reread"; fields: readonly Key[] }
    | { method: "DELETE"; status: 204; guard: "etag"; fields: readonly [] }
  );

function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function scalar(key: Key) {
  return key === "isChecked" ? "boolean" : "string";
}

// Only reviewed, compiled descriptors reach the registry. No request can supply a route or schema.
export function defineChange(descriptor: ChangeSpec) {
  const spec = structuredClone(descriptor);
  const { op, revision, scope, target, version, path, method, fields, ids, consumes, preflight, guard,
    status, operationId, documentation, topic, source, terms, label, description } = spec;
  const guidance = Object.freeze(spec.guidance);
  check([guidance.changed, guidance.reconcile, guidance.consequence].every(value => value.trim()));
  check(["me", "planner", "teams", "drives", "sites", "groups"].includes(target) &&
    /^[\w.-]+$/.test(documentation) && operationId.trim() && operationId !== preflight.operationId);
  check(/\/\{[\w-]+\}$/.test(preflight.path) && ["title", "displayName", "name"].includes(preflight.display));
  const suffix = path.slice(preflight.path.length);
  check(method === "POST" ? path.startsWith(preflight.path) && /^\/[A-Za-z]+$/.test(suffix) &&
    status === 201 && guard === "reread" : path === preflight.path && (
      method === "DELETE" ? status === 204 && guard === "etag" :
        method === "PATCH" && (status === 200 || status === 204) && (guard === "reread" || guard === "etag")));
  const complete = "complete" in spec ? spec.complete : undefined;
  if (complete !== undefined) {
    check(method === "PATCH" && preflight.display === "title" && scope === "Tasks.ReadWrite" &&
      (complete === "status" ? operationId === "me.todo.lists.UpdateTasks" && path === "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}" :
        complete === "percentComplete" && operationId === "planner.UpdateTasks" && path === "/planner/tasks/{plannerTask-id}"));
  }
  const fixed = complete ? { [complete]: complete === "status" ? "completed" : 100 } : undefined;
  check((method === "DELETE" || !!fixed) === (fields.length === 0) && new Set(fields).size === fields.length);
  const keys = Object.values(ids);
  validateConsumers(consumes, keys);
  check(preflight.path.split("{").length === keys.length + 1 && keys.length === Object.keys(consumes).length && new Set(keys).size === keys.length &&
    keys.every(key => Object.hasOwn(consumes, key) && key !== complete && !Object.hasOwn(inputs, key)));
  const projected: Record<string, "id" | "string" | "number" | "boolean"> = { id: "id", [preflight.display]: "string" };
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
    shape[key] = inputs[key];
    params.push(key + ":" + scalar(key));
    if (method === "PATCH") projected[key] = scalar(key);
  }
  if (complete) projected[complete] = complete === "status" ? "string" : "number";
  const schema = z.strictObject(shape);
  check(schema.safeParse(example).success);
  const read = defineRead({
    op, revision, scope, target, version, topic, source, terms, label, description,
    method: "GET", effect: "read", paging: "single", ids, fields: projected,
    path: preflight.path, operationId: preflight.operationId, documentation: preflight.documentation,
    skipSelect: preflight.skipSelect, args: Object.fromEntries(keys.map(key => [key, "id"])),
    example: Object.fromEntries(keys.map(key => [key, spec.example[key]])),
  });
  const preflights = Object.freeze([Object.freeze({ ...read.transport, id: op + ".preflight",
    role: "preflight" as const, consumer: operationId })]);
  const args = z.toJSONSchema(schema);
  const transport = Object.freeze({
    id: op, version, method, path, operationId, documentation, scope, target, effect: "write" as const, authority: op,
    role: "change" as const, paging: "single", projection: JSON.stringify(status === 204 ? {} :
      { id: "id", ...Object.fromEntries(fields.map(key => [key, scalar(key)])), ...(complete && { [complete]: projected[complete] }) }),
    preconditions: JSON.stringify({ args, ids, consumes, fields, fixed, guard, status, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const right = Object.freeze({ id: op, revision, effect: transport.effect, label: label.en,
    description, scopes: Object.freeze([scope]), limits });
  const result = "{intentId:string,status:string,approvalUrl?:string,id?:string,guidance?:string}";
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
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const refs = Object.fromEntries(keys.map(key => [key, parsed.data[key]]));
    const body = fixed ?? Object.fromEntries(fields.map(key => [key, parsed.data[key]]));
    let prepared = false;
    let state: { json: string; url: URL; tag?: string; currentId: unknown; recheck(): void } | undefined;

    async function review(): Promise<EffectReview> {
      authorize();
      check(!prepared);
      state = undefined;
      const proof = await reader.resolveChange(grant, consumes, refs);
      const step = read.plan(proof.args);
      const { current, tag } = await grant.dispatch(op, bearer => {
        authorize();
        proof.recheck();
        const controller = new AbortController();
        const wire = request(step.url, controller, bearer, "GET");
        return reader.prepareMail(grant, controller, async throttle => {
          const response = await send(wire, throttle);
          const data = await graphObject(response, 200);
          check(!Object.hasOwn(data, "@odata.nextLink"));
          const current = step.project(data);
          if (complete) {
            const before = current[complete];
            check(text.safeParse(current.title).success && String(current.title).trim() &&
              (complete === "status" ? typeof before === "string" && ["notStarted", "inProgress", "waitingOnOthers", "deferred"].includes(before) :
                z.int().min(0).max(99).safeParse(before).success));
          }
          const header = response.headers.get("etag");
          const tag = data["@odata.etag"] ?? header;
          if (guard === "etag" || tag !== null) {
            check(typeof tag === "string" && /^(W\/)?"[!#-~]{1,512}"$/.test(tag) && (header === null || header === tag));
            return { current, tag };
          }
          return { current, tag: undefined };
        });
      });
      authorize();
      proof.recheck();
      const url = new URL(step.url);
      url.search = "";
      const target = digest(url.pathname.slice(version.length + 1));
      if (method === "POST") url.pathname += suffix;
      const review = {
        title: label.en, target, expiresAt: proof.expiresAt,
        fields: [
          ...keys.map(key => ({ label: key, value: String(proof.args[key]) })),
          ...Object.entries(current).filter(([key]) => key !== "id")
            .map(([key, value]) => ({ label: "Current " + key, value: JSON.stringify(value) })),
          ...Object.entries(body).map(([key, value]) => ({ label: "New " + key, value: JSON.stringify(value) })),
          ...(guard === "reread" ? [{ label: "Concurrency", value:
            "A simultaneous change after the final check may be lost. There is no atomic version check." }] : []),
        ],
        preconditions: { ids: proof.args, current, tag, body, version, operationId },
      };
      state = { json: JSON.stringify(review), url, tag, currentId: current.id, recheck: proof.recheck };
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
      const wire = request(step.url, controller, bearer, method,
        method === "DELETE" ? undefined : JSON.stringify(body), guard === "etag" ? step.tag : undefined);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        authorize();
        step.recheck();
        try {
          const response = await send(wire, throttle);
          if (response.redirected || response.status !== status) {
            void response.body?.cancel().catch(() => {});
            if (!response.redirected) {
              if ([404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
              if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
            }
          } else if (status === 204) {
            if (!response.body) return { status: "Completed" };
          } else {
            const data = await graphObject(response, status);
            if (!Object.hasOwn(data, "@odata.nextLink") && typeof data.id === "string" && id.test(data.id) &&
                (method === "POST" ? data.id !== step.currentId : data.id === step.currentId) &&
                Object.entries(body).every(([key, value]) => data[key] === value)) return { status: "Completed", id: data.id };
          }
        } catch {
          // A lost or unreadable response cannot disprove a committed change.
        }
        return { status: "Unknown" };
      });
    }

    return { right: op, args: structuredClone(parsed.data), lock: digest([path, refs]), transportRevision: limits, review, prepare };
  }
  const contract = Object.freeze({ right, operation, transport, preflights, guidance, plan });
  contracts.add(contract);
  return contract;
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
