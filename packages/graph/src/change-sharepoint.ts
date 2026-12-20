import { createHash } from "node:crypto";
import { z } from "zod";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { referenceExample, referencePattern } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

export type SharePointChangeSpec = { sharepointAction: "rename" | "create" };

function check(value: unknown): asserts value {
  if (!value) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

const scope = "Sites.ReadWrite.All";
const listPath = "/sites/{site-id}/lists/{list-id}";
const itemPath = listPath + "/items/{listItem-id}";
const parentIds = { "site-id": "siteId", "list-id": "listId" };
const parentRules = {
  siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
  listId: { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] },
};
const itemRules = {
  ...parentRules,
  itemId: { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] },
};
const resolved = z.strictObject({ siteId: identifiers.siteId, listId: identifiers.guid, itemId: identifiers.listItemId });
const title = z.string().min(1).max(255).regex(/^[\p{L}\p{M}\p{N}][\p{L}\p{M}\p{N} ,!?'’()—-]*$/u)
  .refine(value => value === value.trim() && !/\p{Default_Ignorable_Code_Point}/u.test(value));
const reference = (key: keyof typeof itemRules) =>
  z.string().regex(referencePattern).describe("Reference from " + itemRules[key].from.join(" or "));
const itemSchema = z.strictObject({ siteId: reference("siteId"), listId: reference("listId"), itemId: reference("itemId"), title });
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
const itemIdentity = z.object({
  id: identifiers.listItemId, sharepointIds: location.extend({ listItemId: identifiers.listItemId }),
});
const itemMetadata = itemIdentity.extend({ eTag: tag, fields: z.object({ Title: visible.nullable() }) });
const itemParent = z.object({ siteId: identifiers.siteId.optional(), sharepointIds: location.optional() });
const createdItem = itemIdentity.extend({
  fields: z.looseObject({ Title: title, id: identifiers.listItemId.optional() }),
  parentReference: itemParent.optional(),
  "@odata.type": z.literal("#microsoft.graph.listItem").optional(),
  value: z.never().optional(), deleted: z.null().optional(), "@removed": z.never().optional(),
});

// The PATCH response is an open fieldValueSet. Its entity ID is not
// documented as the list item ID. A conflicting ID makes the receipt
// ambiguous, while a matching one never substitutes for the approved Title.
function verifyTitle(fields: Record<string, unknown>, next: string, itemId: string) {
  check(fields.Title === next);
  for (const [name, value] of Object.entries(fields)) {
    const key = name.toLowerCase();
    if (key === "title") check(name === "Title");
    if (key === "id" || key === "listitemid") check(value === itemId);
  }
}

function verifyVersion(result: Record<string, unknown>, header: string | null, previous: string) {
  const tags: unknown[] = header === null ? [] : [header];
  for (const [name, value] of Object.entries(result)) {
    if (["etag", "@odata.etag"].includes(name.toLowerCase())) tags.push(value);
  }
  for (const value of tags) check(tag.safeParse(value).success && value !== previous && value === tags[0]);
}

function request(url: URL, bearer: string, controller: AbortController, update?: { tag?: string; body: string; method: "POST" | "PATCH" }) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (update) {
    if (update.tag) headers.set("If-Match", update.tag);
    headers.set("Content-Type", "application/json");
  }
  return new Request(url, {
    headers, method: update?.method ?? "GET", body: update?.body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
  });
}

async function send(wire: Request, throttle: (wait: number) => void) {
  const response = await fetch(wire);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function build(action: SharePointChangeSpec["sharepointAction"]) {
  const create = action === "create";
  const op = create ? "sharepoint.items.create" : "sharepoint.items.rename";
  const operationId = create ? "sites.lists.CreateItems" : "sites.lists.items.UpdateFields";
  const consumes = create ? parentRules : itemRules;
  const ids = create ? parentIds : { ...parentIds, "listItem-id": "itemId" };
  const schema = create ? itemSchema.omit({ itemId: true }) : itemSchema;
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
  const preflights = Object.freeze(create ? [listCheck] : [listCheck, itemCheck]);
  const args = z.toJSONSchema(schema);
  const transport = Object.freeze(create ? {
    ...common, id: op, path: listPath + "/items", operationId, documentation: "listitem-create", method: "POST" as const,
    effect: "write" as const, role: "change" as const, projection: JSON.stringify({ id: "listItemId" }),
    preconditions: JSON.stringify({ guard: "reread", args, ids, consumes, fields: ["fields.Title"], status: 201, preflights }),
  } : {
    ...common, id: op, path: itemPath + "/fields", operationId, documentation: "listitem-update", method: "PATCH" as const,
    effect: "write" as const, role: "change" as const, projection: JSON.stringify({ Title: "string" }),
    preconditions: JSON.stringify({ guard: "etag", args, ids, consumes, fields: ["Title"], status: 200, preflights }),
  });
  const label = Object.freeze(create ? {
    en: "Create a SharePoint list item", es: "Crear un elemento de lista de SharePoint", ja: "SharePoint リスト項目を作成",
  } : {
    en: "Change a SharePoint list item title", es: "Cambiar el título de un elemento de lista de SharePoint",
    ja: "SharePoint リスト項目のタイトルを変更",
  });
  const guidance = Object.freeze(create ? {
    consequence: "The Microsoft permission covers all sites you can edit. If you approve this change, SharePoint creates one list item with the proposed title. List defaults may fill other fields. People with list access can see it, and rules may notify others or run workflows.",
    reconcile: "Check for a new item with this title in SharePoint before proposing another creation.",
    changed: "The list changed. Check the destination and review a new proposal.",
  } : {
    consequence: "The Microsoft permission covers all sites you can edit. If you approve this change, SharePoint replaces only the Title field of this list item. People with list access can see the change, and list rules may notify others or run workflows.",
    reconcile: "Check the item title and version history in SharePoint before proposing another change.",
    changed: "The list item changed. Read it again and review a new proposal.",
  });
  const limits = digest([1, transport, guidance, label.en]);
  const right = Object.freeze({
    id: op, revision: "1", effect: transport.effect, label: label.en, scopes: Object.freeze([scope]), limits,
    description: create ? "Create a list item using only a plain text title after checking the destination list." :
      "Replace one plain text Title in a SharePoint list after reviewing the item and its current version.",
  });
  const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const operation = Object.freeze({
    op, right: op, topic: "sharepoint.items", source: "SharePoint", effect: transport.effect, label,
    terms: create ? "create list item agregar elemento lista リスト 項目 追加" : "rename list item title cambiar título elemento lista リスト 項目 タイトル 変更",
    example: { siteId: referenceExample, listId: referenceExample, ...(!create && { itemId: referenceExample }), title: "Project update" },
    args, result, signature: op + "(siteId:string,listId:string," + (create ? "" : "itemId:string,") + "title:string) -> " + result,
  });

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
    const payload = create ? { fields: { Title: next } } : { Title: next };
    let prepared = false;
    let state: {
      snapshot: string; url: URL; tag?: string; recheck(): void;
      verifyReceipt(result: Record<string, unknown>, header: string | null): void;
    } | undefined;

    async function review(): Promise<EffectReview> {
      authorize();
      check(!prepared);
      state = undefined;
      const proof = await reader.resolveChange(grant, consumes, refs);
      const resource = (create ? resolved.omit({ itemId: true }) : resolved).safeParse(proof.args);
      check(resource.success);
      const { siteId, listId } = resource.data;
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
      function verifyParent(parent: z.infer<typeof itemParent>) {
        if (parent.siteId !== undefined) check(parent.siteId.toLowerCase() === siteId.toLowerCase());
        if (parent.sharepointIds) verifyLocation(parent.sharepointIds);
      }
      // SharePoint assigns the ID. Confirm the same item in both identity
      // fields, then bind its title and location to the reviewed destination.
      function verifyCreated(result: Record<string, unknown>) {
        const receipt = createdItem.safeParse(result);
        check(receipt.success);
        const { id, fields, sharepointIds, parentReference } = receipt.data;
        check(id === sharepointIds.listItemId);
        verifyTitle(fields, next, id);
        verifyLocation(sharepointIds);
        if (parentReference) verifyParent(parentReference);
      }
      const list = "https://graph.microsoft.com/v1.0/sites/" + encodeURIComponent(siteId) + "/lists/" + listId;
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

      const fields = [
        { label: "Site", value: siteId }, { label: "List", value: parent.data.name }, { label: "List ID", value: listId },
      ];
      const target = ["sharepoint", tenant, collection, web, listId.toLowerCase()];
      let url = list + "/items";
      let currentTitle: string | null | undefined;
      let eTag: string | undefined;
      const itemId = "itemId" in resource.data ? resource.data.itemId : undefined;
      if (!create) {
        check(typeof itemId === "string");
        const item = url + "/" + itemId;
        const { data, header } = await inspect(new URL(item), itemCheck);
        const current = itemMetadata.safeParse(data);
        check(current.success);
        const { sharepointIds } = current.data;
        eTag = current.data.eTag;
        currentTitle = current.data.fields.Title;
        verifyLocation(sharepointIds);
        check(current.data.id === itemId && sharepointIds.listItemId === itemId && currentTitle !== next &&
          (header === null || header === eTag) && (!Object.hasOwn(data, "@odata.etag") || data["@odata.etag"] === eTag));
        fields.push({ label: "Item ID", value: itemId }, { label: "Current title", value: JSON.stringify(currentTitle) });
        target.push(itemId);
        url = item + "/fields";
      }
      fields.push({ label: "New title", value: JSON.stringify(next) });
      const review = {
        title: label.en, expiresAt: proof.expiresAt, target: digest(target), fields,
        preconditions: { ids: resource.data, column: column.data,
          ...(!create && { current: { Title: currentTitle }, tag: eTag }), payload, operationId, version: common.version },
      };
      function verifyReceipt(result: Record<string, unknown>, header: string | null) {
        check(!Object.keys(result).some(key => key.endsWith("@odata.nextLink") || key.endsWith("@odata.deltaLink")));
        if (create) return verifyCreated(result);
        check(typeof itemId === "string" && eTag);
        check((result["@odata.type"] === undefined || result["@odata.type"] === "#microsoft.graph.fieldValueSet") &&
          !Object.hasOwn(result, "@removed") && !["deleted", "value", "fields"].some(key =>
            result[key] !== null && typeof result[key] === "object"));
        verifyTitle(result, next, itemId);
        verifyVersion(result, header, eTag);
        if (Object.hasOwn(result, "parentReference")) verifyParent(itemParent.parse(result.parentReference));
        if (Object.hasOwn(result, "sharepointIds")) {
          const ids = itemIdentity.shape.sharepointIds.safeParse(result.sharepointIds);
          check(ids.success && ids.data.listItemId === itemId);
          verifyLocation(ids.data);
        }
      }
      state = { snapshot: JSON.stringify(review), url: new URL(url), tag: eTag, recheck, verifyReceipt };
      return structuredClone(review);
    }

    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      check(step && !prepared && step.snapshot === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      check(create ? step.tag === undefined : !!step.tag);
      const wire = request(step.url, bearer, controller, { method: transport.method, tag: step.tag, body: JSON.stringify(payload) });
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const response = await send(wire, throttle);
          const status = create ? 201 : 200;
          if (response.status === status) {
            const result = await graphObject(response, status);
            step.verifyReceipt(result, response.headers.get("ETag"));
            return { status: "Completed" };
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
      lock: digest([create ? listPath : itemPath, refs]), review, prepare };
  }

  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresProof: true,
    requiresRights: Object.freeze<string[]>([]) });
}

export function defineSharePointChange(spec: SharePointChangeSpec) {
  check(Object.keys(spec).length === 1 && Object.hasOwn(spec, "sharepointAction") &&
    (spec.sharepointAction === "rename" || spec.sharepointAction === "create"));
  return build(spec.sharepointAction);
}
