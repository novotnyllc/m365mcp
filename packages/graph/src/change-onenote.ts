import { createHash } from "node:crypto";
import { z } from "zod";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, id, object } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

export type OneNoteChangeSpec = { notesAction: "createPage" | "appendPage" };

const section = "/me/onenote/sections/{onenoteSection-id}";
const page = "/me/onenote/pages/{onenotePage-id}";
const appendId = "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content";
const visible = (value: string) => !!value.trim() &&
  !/[\p{Default_Ignorable_Code_Point}\p{Zl}\p{Zp}]|\/\/|(?:https?|data|file|onenote|javascript|mailto):|www\./iu.test(value);
const name = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cf}\p{Cs}]+$/u).refine(visible);
const plain = z.string().min(1).max(1500).regex(/^(?:[^\p{Cc}\p{Cf}\p{Cs}]|\n)+$/u).refine(visible);
const resource = z.string().regex(id);
const parentNotebook = z.object({ id: resource, displayName: name, userRole: z.literal("Owner"), isShared: z.boolean() });
const identity = { id: resource, lastModifiedDateTime: z.iso.datetime({ offset: true }), parentNotebook };
const currentPage = z.object({ ...identity, title: name, parentSection: z.object({ id: resource, displayName: name }) });
const currentSection = z.object({ ...identity, displayName: name });

function requireValid(condition: unknown): asserts condition {
  if (!condition) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

// Input is text, never a selector, command, HTML fragment or multipart body.
function escape(value: string) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;").replaceAll("'", "&#39;").replaceAll("\n", "<br/>");
}

function wire(url: URL, bearer: string, controller: AbortController, method: "GET" | "POST" | "PATCH", body?: string) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (method !== "GET") headers.set("Content-Type", method === "POST" ? "text/html; charset=utf-8" : "application/json");
  return new Request(url, { method, ...(method !== "GET" && { body }), headers, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

async function outcome(response: Response, status: number, title: string | undefined, sectionId: string): Promise<EffectOutcome> {
  if (response.redirected || response.status !== status) {
    void response.body?.cancel().catch(() => {});
    if (!response.redirected) {
      if ([404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
      if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
    }
  } else if (status === 204) {
    if (!response.body) return { status: "Completed" };
  } else {
    const data = await graphObject(response, 201);
    if (typeof data.id === "string" && id.test(data.id) && data.id !== sectionId && data.title === title &&
        !Object.hasOwn(data, "@odata.nextLink") && (data.parentSection === undefined ||
        object(data.parentSection) && data.parentSection.id === sectionId)) return { status: "Completed" };
  }
  return { status: "Unknown" };
}

export function defineOneNoteChange(spec: OneNoteChangeSpec) {
  requireValid(Object.keys(spec).length === 1 && Object.hasOwn(spec, "notesAction") &&
    (spec.notesAction === "createPage" || spec.notesAction === "appendPage"));
  const { notesAction } = spec;
  const create = notesAction === "createPage";
  const op = "onenote." + notesAction;
  const scope = create ? "Notes.Create" : "Notes.ReadWrite";
  const status = create ? 201 : 204;
  const method = create ? "POST" : "PATCH";
  const operationId = create ? "me.onenote.sections.CreatePages" : appendId;
  const ids = create ? { "onenoteSection-id": "sectionId" } : { "onenotePage-id": "pageId" };
  const consumes: Consumes = {
    notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] },
    sectionId: { kind: "onenote.section", from: ["onenote.notebookSections"], parents: ["notebookId"] },
    ...(!create && { pageId: { kind: "onenote.page", from: ["onenote.pages"], parents: ["sectionId"] } }),
  };
  const requiresRights = Object.freeze(Object.values(consumes).flatMap(rule => rule.from));
  const shape: Record<string, z.ZodString> = {};
  const example: Record<string, string> = {};
  for (const [key, rule] of Object.entries(consumes)) {
    shape[key] = z.string().regex(referencePattern).describe("Reference from " + rule.from.join(" or "));
    example[key] = referenceExample;
  }
  if (create) {
    shape.title = name;
    example.title = "Travel checklist";
  }
  shape.text = plain;
  example.text = "Confirm train times.";
  const schema = z.strictObject(shape);
  const args = z.toJSONSchema(schema);
  const label = Object.freeze(create
    ? { en: "Create a OneNote page", es: "Crear una página de OneNote", ja: "OneNote ページを作成" }
    : { en: "Append text to a OneNote page", es: "Añadir texto a una página de OneNote", ja: "OneNote ページにテキストを追記" });
  const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const operation = Object.freeze({
    op, right: op, effect: "write" as const, topic: "onenote.pages", source: "OneNote", label, args, example,
    terms: Object.values(label).join(" "), result, signature: op + "(" + Object.keys(shape).map(k => k + ":string").join(",") + ") -> " + result,
  });
  const fields = create ? ["title", "text"] : ["text"];
  const select = create ? "id,displayName,lastModifiedDateTime" : "id,title,lastModifiedDateTime";
  const expand = create ? "parentNotebook" : "parentNotebook,parentSection";
  const fixed = create ? undefined : { action: "append", target: "body" };
  const common = { target: "me", version: "v1.0", scope, authority: op, paging: "single" } as const;
  const preflight = Object.freeze({
    ...common, id: op + ".preflight", role: "preflight" as const, consumer: operationId, effect: "read" as const, method: "GET" as const,
    path: create ? section : page, operationId: create ? "me.onenote.GetSections" : "me.onenote.GetPages",
    documentation: create ? "onenotesection-get" : "page-get",
    projection: JSON.stringify({ fields: select.split(","), parentNotebook: ["id", "displayName", "isShared", "userRole"],
      ...(!create && { parentSection: ["id", "displayName"] }) }),
    preconditions: JSON.stringify({ ids, select, expand, userRole: "Owner", consumes }),
  });
  const preflights = Object.freeze([preflight]);
  const transport = Object.freeze({
    ...common, id: op, role: "change" as const, method, effect: "write" as const,
    path: create ? section + "/pages" : page + "/content", operationId,
    documentation: create ? "section-post-pages" : "page-update",
    projection: JSON.stringify(create ? { id: "id", title: "string" } : {}),
    preconditions: JSON.stringify({ guard: "reread", notesAction, args, ids, consumes, fields, fixed, status,
      encoding: create ? "text/html" : "application/json", requiresRights, preflights }),
  });
  const guidance = Object.freeze(create ? {
    consequence: "Create a page in the selected section. Everyone who can access the notebook may see the title and text.",
    reconcile: "If the result is unknown, check the section for the new page before trying again to avoid a duplicate.",
    changed: "The section or its notebook changed. Check the destination and review a fresh proposal.",
  } : {
    consequence: "Append a paragraph to the selected page. Everyone who can access the notebook may see the added text.",
    reconcile: "If the result is unknown, check the end of the page before trying again to avoid a duplicate.",
    changed: "The page or its notebook changed. Check the destination and review a fresh proposal.",
  });
  const limits = digest([1, transport, guidance, label.en]);
  const right = Object.freeze({ id: op, revision: "1", label: label.en, effect: "write" as const,
    scopes: Object.freeze([scope]), limits, description: label.en + " in a direct section of a notebook you own. Review the destination and plain text." });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      requireValid(grant.rights.some(r => r.id === op && r.effect === "write" && r.revision === right.revision &&
        r.limits === limits && r.scopes.length === 1 && r.scopes[0] === scope));
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success || !parsed.data.text || create && !parsed.data.title) throw new GraphError("invalid_arguments");
    const values = parsed.data;
    const refs = Object.fromEntries(Object.keys(consumes).map(key => [key, values[key]]));
    const content = "<p>" + escape(parsed.data.text) + "</p>";
    const body = create ? "<!DOCTYPE html><html><head><title>" + escape(values.title ?? "") +
      "</title></head><body>" + content + "</body></html>" : JSON.stringify([{ ...fixed, content }]);
    let prepared = false;
    let state: { approved: string; url: URL; sectionId: string; recheck(): void } | undefined;
    async function review(): Promise<EffectReview> {
      authorize();
      requireValid(!prepared);
      state = undefined;
      const proof = await reader.resolveChange(grant, consumes, refs);
      const { notebookId, sectionId, pageId } = proof.args;
      requireValid(typeof notebookId === "string" && id.test(notebookId) && typeof sectionId === "string" && id.test(sectionId));
      const targetId = create ? sectionId : pageId;
      requireValid(typeof targetId === "string" && id.test(targetId));
      const path = preflight.path.replace(/\{[\w-]+\}/, encodeURIComponent(targetId));
      const endpoint = new URL("https://graph.microsoft.com/v1.0" + path);
      endpoint.searchParams.set("$select", select);
      endpoint.searchParams.set("$expand", expand);
      function recheck() { authorize(); proof.recheck(); }
      const current = await grant.dispatch(op, bearer => {
        recheck();
        const controller = new AbortController();
        const request = wire(endpoint, bearer, controller, "GET");
        return reader.prepareMail(grant, controller, async throttle => {
          recheck();
          const data = await graphObject(await send(request, throttle), 200);
          requireValid(!Object.hasOwn(data, "@odata.nextLink"));
          const parsed = (create ? currentSection : currentPage).safeParse(data);
          requireValid(parsed.success && parsed.data.id === targetId && parsed.data.parentNotebook.id === notebookId);
          if ("parentSection" in parsed.data) requireValid(parsed.data.parentSection.id === sectionId);
          return parsed.data;
        });
      });
      recheck();
      const review = {
        title: label.en, target: digest(["onenote", "section", sectionId]), expiresAt: proof.expiresAt,
        fields: [
          { label: "Notebook", value: current.parentNotebook.displayName },
          { label: "Notebook ID", value: notebookId },
          { label: "Shared with others", value: String(current.parentNotebook.isShared) },
          { label: "Section", value: "parentSection" in current ? current.parentSection.displayName : current.displayName },
          { label: "Section ID", value: sectionId },
          ...("title" in current ? [{ label: "Page", value: current.title }, { label: "Page ID", value: current.id }] : []),
          { label: "Last modified", value: current.lastModifiedDateTime },
          ...fields.map(field => ({ label: "New " + field, value: JSON.stringify(values[field]) })),
          { label: "Concurrency", value: "The destination can change after the last check. There is no atomic version check." },
        ],
        preconditions: { current, operationId, bodyDigest: digest(body) },
      };
      state = { approved: JSON.stringify(review), url: new URL("https://graph.microsoft.com/v1.0" + path +
        (create ? "/pages" : "/content")), sectionId, recheck };
      return structuredClone(review);
    }
    function prepare(approved: EffectReview, bearer: string) {
      const current = state;
      state = undefined;
      requireValid(!prepared && current && JSON.stringify(approved) === current.approved);
      prepared = true;
      current.recheck();
      const controller = new AbortController();
      const request = wire(current.url, bearer, controller, method, body);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        current.recheck();
        try {
          return await outcome(await send(request, throttle), status, values.title, current.sectionId);
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: op, transportRevision: limits, args: structuredClone(values), lock: digest([section, refs.sectionId]), review, prepare };
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresRights, requiresProof: true });
}
