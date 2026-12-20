import { createHash } from "node:crypto";
import { z } from "zod";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { referenceExample, referencePattern } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

export type SharePointChangeSpec = { sharepointAction: "rename" };

function check(value: unknown): asserts value {
  if (!value) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

const op = "sharepoint.items.rename";
const scope = "Sites.ReadWrite.All";
const operationId = "sites.lists.items.UpdateFields";
const listPath = "/sites/{site-id}/lists/{list-id}";
const itemPath = listPath + "/items/{listItem-id}";
const ids = { "site-id": "siteId", "list-id": "listId", "listItem-id": "itemId" };
const consumes = {
  siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
  listId: { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] },
  itemId: { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] },
};
const resolved = z.strictObject({ siteId: identifiers.siteId, listId: identifiers.guid, itemId: identifiers.listItemId });
const title = z.string().min(1).max(255).regex(/^[\p{L}\p{M}\p{N}][\p{L}\p{M}\p{N} ,!?'’()—-]*$/u)
  .refine(value => value === value.trim() && !/\p{Default_Ignorable_Code_Point}/u.test(value));
const reference = (key: keyof typeof consumes) =>
  z.string().regex(referencePattern).describe("Reference from " + consumes[key].from.join(" or "));
const schema = z.strictObject({ siteId: reference("siteId"), listId: reference("listId"), itemId: reference("itemId"), title });
const tag = z.string().regex(/^"[!#-~]{1,512}"$/);
const visible = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]+$/u).refine(s => !!s.trim());
const location = z.object({
  tenantId: identifiers.guid, siteId: identifiers.guid, webId: identifiers.guid, listId: identifiers.guid,
});
const listMetadata = z.object({
  id: identifiers.guid, name: visible, list: z.object({ template: z.literal("genericList"), hidden: z.literal(false) }),
  system: z.null().optional(), sharepointIds: location, columns: z.array(z.object({ name: z.string() })).max(512),
});
const titleColumn = z.object({
  id: identifiers.guid, name: z.literal("Title"), displayName: z.literal("Title"),
  hidden: z.literal(false), readOnly: z.literal(false),
  text: z.object({ allowMultipleLines: z.literal(false), appendChangesToExistingText: z.literal(false),
    maxLength: z.int().min(1).max(255) }),
});
const itemMetadata = z.object({
  id: identifiers.listItemId, eTag: tag, sharepointIds: location.extend({ listItemId: identifiers.listItemId }),
  fields: z.object({ Title: visible.nullable() }),
});

const common = { authority: op, scope, version: "v1.0", target: "sites", paging: "single" } as const;
function preflight(suffix: string, path: string, lookup: string, documentation: string,
  guard: string, select: string, expand: string) {
  return Object.freeze({
    ...common, id: op + suffix, operationId: lookup, path, documentation, role: "preflight" as const,
    consumer: operationId, method: "GET" as const, effect: "read" as const,
    projection: JSON.stringify([...select.split(","), expand.split("(")[0]]),
    preconditions: JSON.stringify({ guard, select, expand }),
  });
}
const listCheck = preflight(".preflight", listPath, "sites.GetLists", "list-get", "genericList",
  "id,name,list,system,sharepointIds", "columns(select=id,name,displayName,readOnly,hidden,text)");
const itemCheck = preflight(".preflight2", itemPath, "sites.lists.GetItems", "listitem-get", "etag",
  "id,eTag,sharepointIds", "fields(select=Title)");
const preflights = Object.freeze([listCheck, itemCheck]);
const args = z.toJSONSchema(schema);
const transport = Object.freeze({
  ...common, id: op, path: itemPath + "/fields", operationId, documentation: "listitem-update", method: "PATCH" as const,
  effect: "write" as const, role: "change" as const, projection: JSON.stringify({ Title: "string" }),
  preconditions: JSON.stringify({ guard: "etag", args, ids, consumes, fields: ["Title"], status: 200, preflights }),
});
const label = Object.freeze({
  en: "Change a SharePoint list item title", es: "Cambiar el título de un elemento de lista de SharePoint",
  ja: "SharePoint リスト項目のタイトルを変更",
});
const guidance = Object.freeze({
  consequence: "The Microsoft permission covers all sites you can edit. This approval replaces only the Title field of this list item. People with list access can see the change, and list rules may notify others or run workflows.",
  reconcile: "Check the item title and version history in SharePoint before proposing another change.",
  changed: "The list item changed. Read it again and review a new proposal.",
});
const limits = digest([1, transport, guidance, label.en]);
const right = Object.freeze({
  id: op, revision: "1", effect: transport.effect, label: label.en, scopes: Object.freeze([scope]), limits,
  description: "Replace one plain text Title in a SharePoint list after reviewing the item and its current version.",
});
const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
const operation = Object.freeze({
  op, right: op, topic: "sharepoint.items", source: "SharePoint", effect: transport.effect, label,
  terms: "rename list item title cambiar título elemento lista リスト 項目 タイトル 変更",
  example: { siteId: referenceExample, listId: referenceExample, itemId: referenceExample, title: "Project update" },
  args, result, signature: op + "(siteId:string,listId:string,itemId:string,title:string) -> " + result,
});

function request(url: URL, bearer: string, controller: AbortController, update?: { tag: string; body: string }) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (update) {
    headers.set("If-Match", update.tag);
    headers.set("Content-Type", "application/json");
  }
  return new Request(url, {
    headers, method: update ? "PATCH" : "GET", body: update?.body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
  });
}

async function send(wire: Request, throttle: (wait: number) => void) {
  const response = await fetch(wire);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
  function authorize() {
    grant.recheck();
    check(grant.rights.some(r => r.id === op && r.effect === right.effect && r.limits === limits &&
      r.revision === right.revision && r.scopes.length === 1 && r.scopes[0] === scope));
  }
  authorize();
  const parsed = schema.safeParse(input);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  const { title: next, ...refs } = parsed.data;
  const payload = { Title: next };
  let prepared = false;
  let state: { snapshot: string; url: URL; tag: string; recheck(): void } | undefined;

  async function review(): Promise<EffectReview> {
    authorize();
    check(!prepared);
    state = undefined;
    const proof = await reader.resolveChange(grant, consumes, refs);
    const resource = resolved.safeParse(proof.args);
    check(resource.success);
    const { siteId, listId, itemId } = resource.data;
    const [, collection, web] = siteId.toLowerCase().split(",");
    const tenant = grant.identity.tid.toLowerCase();
    function recheck() {
      authorize();
      proof.recheck();
    }
    function verifyLocation(ids: z.infer<typeof location>) {
      check(ids.tenantId.toLowerCase() === tenant && ids.siteId.toLowerCase() === collection &&
        ids.webId.toLowerCase() === web && ids.listId.toLowerCase() === listId.toLowerCase());
    }
    const list = "https://graph.microsoft.com/v1.0/sites/" + encodeURIComponent(siteId) + "/lists/" + listId;
    const item = list + "/items/" + itemId;
    async function inspect(url: URL, pre: typeof listCheck) {
      const { select, expand } = JSON.parse(pre.preconditions);
      url.searchParams.set("$select", select);
      url.searchParams.set("$expand", expand);
      recheck();
      const snapshot = await grant.dispatch(op, bearer => {
        recheck();
        const controller = new AbortController();
        const wire = request(url, bearer, controller);
        return reader.prepareMail(grant, controller, async throttle => {
          recheck();
          const response = await send(wire, throttle);
          const data = await graphObject(response, 200);
          check(!Object.keys(data).some(key => key.endsWith("@odata.nextLink")));
          return { data, header: response.headers.get("ETag") };
        });
      });
      recheck();
      return snapshot;
    }
    const metadata = await inspect(new URL(list), listCheck);
    const parent = listMetadata.safeParse(metadata.data);
    check(parent.success && parent.data.id.toLowerCase() === listId.toLowerCase());
    verifyLocation(parent.data.sharepointIds);
    const matches = parent.data.columns.flatMap((column, i) => column.name.toLowerCase() === "title" ? [i] : []);
    const index = matches[0];
    check(matches.length === 1 && index !== undefined && Array.isArray(metadata.data.columns));
    const column = titleColumn.safeParse(metadata.data.columns[index]);
    check(column.success && next.length <= column.data.text.maxLength);

    const { data, header } = await inspect(new URL(item), itemCheck);
    const current = itemMetadata.safeParse(data);
    check(current.success);
    const { eTag, fields, sharepointIds } = current.data;
    verifyLocation(sharepointIds);
    check(current.data.id === itemId && sharepointIds.listItemId === itemId && fields.Title !== next &&
      (header === null || header === eTag) && (!Object.hasOwn(data, "@odata.etag") || data["@odata.etag"] === eTag));
    const review = {
      title: label.en, expiresAt: proof.expiresAt,
      target: digest(["sharepoint", tenant, collection, web, listId.toLowerCase(), itemId]),
      fields: [
        { label: "Site", value: siteId }, { label: "List", value: parent.data.name },
        { label: "List ID", value: listId }, { label: "Item ID", value: itemId },
        { label: "Current title", value: JSON.stringify(fields.Title) }, { label: "New title", value: JSON.stringify(next) },
      ],
      preconditions: { ids: resource.data, column: column.data, current: fields, tag: eTag, payload, operationId, version: common.version },
    };
    state = { snapshot: JSON.stringify(review), url: new URL(item + "/fields"), tag: eTag, recheck };
    return structuredClone(review);
  }

  function prepare(approved: EffectReview, bearer: string) {
    const step = state;
    state = undefined;
    check(step && !prepared && step.snapshot === JSON.stringify(approved));
    prepared = true;
    step.recheck();
    const controller = new AbortController();
    const wire = request(step.url, bearer, controller, { tag: step.tag, body: JSON.stringify(payload) });
    return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
      step.recheck();
      try {
        const response = await send(wire, throttle);
        if (response.status === 200) {
          const result = await graphObject(response, 200);
          if (!Object.hasOwn(result, "@odata.nextLink") && result.Title === next) return { status: "Completed" };
        } else {
          void response.body?.cancel().catch(() => {});
          if (!response.redirected) {
            if ([404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
            if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
          }
        }
      } catch {
        // A dropped response cannot disprove that SharePoint committed the title.
      }
      return { status: "Unknown" };
    });
  }
  return { right: op, transportRevision: limits, args: structuredClone(parsed.data),
    lock: digest([itemPath, refs]), review, prepare };
}

export function defineSharePointChange(spec: SharePointChangeSpec) {
  check(Object.keys(spec).length === 1 && Object.hasOwn(spec, "sharepointAction") && spec.sharepointAction === "rename");
  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresProof: true,
    requiresRights: Object.freeze<string[]>([]) });
}
