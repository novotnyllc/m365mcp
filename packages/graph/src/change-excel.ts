import { createHash } from "node:crypto";
import { z } from "zod";
import { inspectItem, check } from "./changes/documents-target.ts";
import { addition, newWorksheet } from "./change-excel-sheet.ts";
import { effectReceipt } from "./effect-receipt.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { checkNamedFile, fileEvidence } from "./file-evidence.ts";
import { homeActor, homeSelect } from "./changes/documents-home.ts";
import { GraphError } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { referenceExample, referencePattern } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";
import { workbookDigest, workbookHelpers } from "./workbook.ts";
import { a1, addressSegment } from "./workbook-selection.ts";

export type ExcelChangeSpec = { excelAction: "comment" | "addWorksheet" };

const op = "excel.comments.create";
const scope = "Files.ReadWrite";
const itemPath = "/me/drive/items/{driveItem-id}";
const sheetPath = itemPath + "/workbook/worksheets/{id|name}";
const operationId = "beta:api/workbookcomment-post-comments.md#POST /me/drive/items/{}/workbook/comments";
const consumes = {
  driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list", "files.drive.root.byName.get"],
    parents: ["driveId"] },
  worksheetId: { kind: "excel.worksheet", from: ["excel.worksheets.list"], parents: ["driveId", "driveItemId"] },
};
const reference = (key: keyof typeof consumes) =>
  z.string().regex(referencePattern).describe("Reference from " + consumes[key].from.join(" or "));
const schema = z.strictObject({
  driveId: reference("driveId"), driveItemId: reference("driveItemId"), worksheetId: reference("worksheetId"),
  address: z.string().regex(/^[A-Z]{1,3}[1-9]\d{0,6}$/).refine(s => a1.safeParse(s).success),
  content: z.string().min(1).max(500).regex(/^[\p{L}\p{M}\p{N} ,!?¿¡'’()—、。！？.-]+$/u)
    .refine(s => s.trim() === s && /\p{L}|\p{N}/u.test(s) &&
      !/[\p{Default_Ignorable_Code_Point}]|[\p{L}\p{N}]\.[\p{L}\p{N}]/u.test(s)),
});
const resolved = z.strictObject({
  driveId: identifiers.driveId, driveItemId: identifiers.driveItemId, worksheetId: identifiers.bracedGuid,
});
const worksheet = z.strictObject({
  id: identifiers.bracedGuid, name: z.string().regex(/^[A-Za-z_][A-Za-z0-9_]{0,30}$/),
  visibility: z.literal("Visible"), "@odata.context": z.string().optional(),
});
const receipt = z.strictObject({
  id: identifiers.bracedGuid, contentType: z.literal("plain"), content: z.string(), cellAddress: z.string(),
  richContent: z.literal(""), mentions: z.tuple([]), "@odata.context": z.string().optional(),
  "@odata.type": z.literal("#microsoft.graph.workbookComment").optional(),
});

function digest(data: unknown) {
  return createHash("sha256").update(JSON.stringify(data)).digest("base64url");
}

const common = { authority: op, target: "me", scope, paging: "single" } as const;
function lookup(range: boolean) {
  const documentation = range ? "range-get" : "worksheet-get";
  const path = sheetPath + (range ? "/" + addressSegment : "");
  const fields = range ? ["address", "rowCount", "columnCount", "cellCount"] : ["id", "name", "visibility"];
  const normalized = path.replace("{driveItem-id}", "{}").replace("{id|name}", "{}").replace("{address}", "<address>");
  return Object.freeze({
    ...common, role: "preflight" as const, consumer: operationId, version: "v1.0" as const,
    id: op + (range ? ".preflight2" : ".preflight"), effect: "read" as const, method: "GET" as const,
    path, documentation, operationId: "v1.0:api/" + documentation + ".md#GET " + normalized,
    projection: JSON.stringify(fields), preconditions: JSON.stringify({
      args: { driveId: "driveId", driveItemId: "driveItemId", worksheetId: "bracedGuid", ...(range && { address: "a1" }) },
      ids: { "driveItem-id": "driveItemId", "id|name": "worksheetId" }, consumes,
    }),
  });
}
const sheetGet = lookup(false);
const cellGet = lookup(true);
const preflights = Object.freeze([sheetGet, cellGet]);
const args = z.toJSONSchema(schema);
const transport = Object.freeze({
  ...common, id: op, operationId, role: "change" as const, method: "POST" as const, version: "beta" as const,
  documentation: "workbookcomment-post-comments", path: itemPath + "/workbook/comments", effect: "write" as const,
  projection: JSON.stringify(["id", "cellAddress", "content", "contentType", "richContent", "mentions"]),
  preconditions: JSON.stringify({ guard: "workbookComment", args, consumes, status: 201,
    fixed: { contentType: "plain" }, fields: ["address", "content"], metadata: homeSelect,
    workbookHelpers: workbookHelpers(operationId, op).slice(0, 1), preflights }),
});
const label = Object.freeze({
  en: "Post an Excel comment", es: "Publicar un comentario de Excel", ja: "Excel にコメントを投稿",
});
const guidance = Object.freeze({
  consequence: "Post one plain comment visible to current and future workbook readers. Excel may notify others. A sheet rename or replacement after the final check could redirect the comment. There is no undo here.",
  reconcile: "Check the workbook and cell in Excel for your comment. Do not retry while the outcome is uncertain. Any new request requires fresh approval.",
  changed: "The workbook or sheet changed. Read it again and review a new proposal.",
});
const right = Object.freeze({
  id: op, revision: "1", effect: transport.effect, label: label.en, scopes: Object.freeze([scope]),
  limits: digest([1, transport, guidance, label.en]),
  description: "Post one plain comment without mentions on a reviewed cell in your own business OneDrive workbook. The Microsoft permission can also change files.",
});
const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
const operation = Object.freeze({
  op, right: op, topic: "excel.comments", source: "Excel", label, effect: transport.effect, args, result,
  terms: "excel workbook comment cell comentar celda libro Excel コメント セル ブック",
  example: { driveId: referenceExample, driveItemId: referenceExample, worksheetId: referenceExample,
    address: "A1", content: "Please check this total." },
  signature: op + "(driveId:string,driveItemId:string,worksheetId:string,address:string,content:string) -> " + result,
});

function request(url: URL, bearer: string, controller: AbortController, body?: string) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (body) headers.set("Content-Type", "application/json");
  return new Request(url, { headers, redirect: "manual", method: body ? "POST" : "GET", body,
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

async function send(wire: Request, throttle: (wait: number) => void) {
  wire.signal.throwIfAborted();
  const response = await fetch(wire);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

const comment = { schema, consumes, right, operation, transport, guidance, preflights };

function plan(action: typeof comment | typeof addition, grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
  const { right, transport, schema, consumes } = action;
  const { id: op, operationId } = transport;
  function authorize() {
    grant.recheck();
    check(grant.rights.some(r => r.id === op && r.revision === right.revision && r.effect === right.effect &&
      r.limits === right.limits && r.scopes.length === 1 && r.scopes[0] === scope));
  }
  authorize();
  const parsed = schema.safeParse(input);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  const data = parsed.data;
  const refs = { driveId: data.driveId, driveItemId: data.driveItemId,
    ...("worksheetId" in data && { worksheetId: data.worksheetId }) };
  let prepared = false, reviewing = false;
  let state: { snapshot: string; url: URL; payload: string; recheck(): void; corroborate(data: unknown): Promise<void> } | undefined;

  async function inspect() {
    const proof = await reader.resolveChange(grant, consumes, refs);
    const ids = ("worksheetId" in data ? resolved : resolved.omit({ worksheetId: true })).parse(proof.args);
    const { driveId, driveItemId } = ids;
    const worksheetId = "worksheetId" in ids ? identifiers.bracedGuid.parse(ids.worksheetId) : undefined;
    const snapshot = proof.workbooks.get("driveItemId");
    const stamp = proof.files.get("driveItemId");
    check(proof.business.has("driveId") && snapshot && (!worksheetId || snapshot === proof.workbooks.get("worksheetId")) &&
      stamp?.kind === "xlsx");
    function recheck() {
      authorize();
      proof.recheck();
    }
    const endpoint = (version: string, path: string) => new URL("https://graph.microsoft.com/" + version +
      path.replace("{driveItem-id}", encodeURIComponent(driveItemId))
        .replace("{id|name}", encodeURIComponent(worksheetId ?? "")).replace("{address}", "address" in data ? data.address : ""));
    async function get(path: string, fields: readonly string[]) {
      const url = endpoint("v1.0", path);
      url.searchParams.set("$select", fields.join(","));
      recheck();
      const data = await grant.dispatch(op, token => {
        recheck();
        const controller = new AbortController();
        const wire = request(url, token, controller);
        return reader.prepareMail(grant, controller, async throttle => {
          recheck();
          const response = await send(wire, throttle);
          check(!response.url || response.url === wire.url);
          return graphObject(response, 200);
        });
      });
      recheck();
      return data;
    }
    // Match the sealed file and its realm on both sides of the workbook lookups.
    async function metadata() {
      const row = await get(itemPath, homeSelect);
      const parent = stamp?.parentId ? { driveId, parentId: stamp.parentId } : undefined;
      const { tid: tenant, oid } = grant.identity;
      if (proof.namedRoot) checkNamedFile(row, tenant, proof.args, stamp);
      check(homeActor(row.createdBy, oid) && homeActor(row.lastModifiedBy, oid));
      check(row.id === driveItemId && workbookDigest(row) === snapshot &&
        fileEvidence(row, tenant, parent)?.digest === stamp?.digest);
      return inspectItem(row, tenant, driveId, parent);
    }
    async function readSheet() {
      const row = worksheet.parse(await get(sheetGet.path, JSON.parse(sheetGet.projection)));
      check(row.id === worksheetId);
      return row.name;
    }
    async function inspectCell(address: string, content: string) {
      check(worksheetId);
      const sheet = await readSheet();
      const cellAddress = sheet + "!" + address;
      const cell = await get(cellGet.path, JSON.parse(cellGet.projection));
      check(cell.address === cellAddress && cell.cellCount === 1 && cell.rowCount === 1 && cell.columnCount === 1 &&
        Object.keys(cell).every(k => ["address", "rowCount", "columnCount", "cellCount", "@odata.context"].includes(k)));
      return {
        sheet, payload: { cellAddress, content, contentType: "plain" }, evidence: {},
        fields: [{ label: "Cell", value: cellAddress }, { label: "Comment", value: content }],
        async corroborate(result: unknown) {
          const saved = receipt.parse(result);
          check(saved.content === content && saved.cellAddress === cellAddress);
          // A name-based POST can race a transient rename even with this second ID check.
          check(await readSheet() === sheet);
        },
      };
    }
    const item = await metadata();
    const { sheet, payload, evidence, fields, corroborate } = "name" in data ?
      await newWorksheet(data.name, get) : await inspectCell(data.address, data.content);
    check(JSON.stringify(await metadata()) === JSON.stringify(item));
    const review: EffectReview = {
      title: right.label, target: digest(["files.drive", driveId]), expiresAt: proof.expiresAt,
      fields: [{ label: "Folder", value: item.parentPath }, { label: "Workbook", value: item.name },
        { label: "Version", value: snapshot.slice(0, 12) }, { label: "Worksheet", value: sheet }, ...fields],
      preconditions: { ids, item, snapshot, sheet, payload, operationId, ...evidence },
    };
    state = { snapshot: JSON.stringify(review), url: endpoint(transport.version, transport.path),
      payload: JSON.stringify(payload), recheck, corroborate };
    return review;
  }

  async function review() {
    authorize();
    check(!reviewing && !prepared);
    state = undefined;
    reviewing = true;
    try { return await inspect(); } finally { reviewing = false; }
  }

  function prepare(approved: EffectReview, bearer: string) {
    const step = state;
    state = undefined;
    check(step && !prepared && !reviewing && step.snapshot === JSON.stringify(approved));
    prepared = true;
    step.recheck();
    const controller = new AbortController();
    const wire = request(step.url, bearer, controller, step.payload);
    return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
      step.recheck();
      try {
        const response = await send(wire, throttle);
        const outcome = await effectReceipt(response, wire.url, 201);
        if (outcome) return outcome;
        await step.corroborate(await graphObject(response, 201));
        step.recheck();
        return { status: "Completed" };
      } catch {
        return { status: "Unknown" };
      }
    });
  }
  return { right: op, transportRevision: right.limits, args: structuredClone(parsed.data),
    lock: digest(["files.drive", refs.driveId]), review, prepare };
}

export function defineExcelChange(spec: ExcelChangeSpec) {
  check(Object.keys(spec).length === 1 && Object.hasOwn(spec, "excelAction") &&
    (spec.excelAction === "comment" || spec.excelAction === "addWorksheet"));
  const action = spec.excelAction === "comment" ? comment : addition;
  const { right, operation, transport, guidance, preflights } = action;
  return Object.freeze({ right, operation, transport, guidance, preflights,
    plan: (grant: GraphGrant, input: unknown, reader: MailReader) => plan(action, grant, input, reader),
    requiresProof: true, requiresRights: Object.freeze<string[]>([]) });
}
