import { createHash } from "node:crypto";
import { z } from "zod";
import { readBytes, readFileBytes } from "../bytes.ts";
import { createDocument, documentByteLimit, documentMime, updateDocument } from "../documents.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "../effects.ts";
import { fileEvidence } from "../file-evidence.ts";
import { GraphError, object } from "../mail.ts";
import { docxDocument, itemGet, pptxDocument, textRange } from "../reads/files.ts";
import { referenceExample, referencePattern } from "../references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "../transport.ts";
import { check, fileName, inspectItem, outcome, select, targetIds, type Format } from "./documents-target.ts";

const actions = {
  "text.create": ["text", "Create a text file", "Crear un archivo de texto", "テキストファイルを作成"],
  "docx.create": ["docx", "Create a Word document", "Crear un documento de Word", "Word 文書を作成"],
  "pptx.create": ["pptx", "Create a PowerPoint slide", "Crear una presentación de PowerPoint", "PowerPoint スライドを作成"],
  "text.replace": ["text", "Replace text in a text file", "Reemplazar texto en un archivo de texto", "テキストファイルの文字列を置換"],
  "docx.replace": ["docx", "Replace text in Word", "Reemplazar texto en Word", "Word 文書の文字列を置換"],
  "pptx.replace": ["pptx", "Replace text in PowerPoint", "Reemplazar texto en PowerPoint", "PowerPoint の文字列を置換"],
} as const;
export type DocumentChangeSpec = { documentAction: keyof typeof actions };
const itemPath = "/drives/{drive-id}/items/{driveItem-id}";
const ids = { "drive-id": "driveId", "driveItem-id": "driveItemId" };
const consumes = {
  driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"] },
};
const refs = {
  driveId: z.string().regex(referencePattern).describe("Reference from files.drives.list"),
  driveItemId: z.string().regex(referencePattern).describe("Reference from files.drive.root.children.list or files.drive.item.children.list"),
};
const text = z.string().min(1).max(4000).regex(/^[^\p{Cc}\p{Cs}\p{Cf}\uFFFE\uFFFF\u2028\u2029]+$/u)
  .regex(/^\S(?:.*\S)?$/u);
const scope = "Files.ReadWrite";
const mime = { text: "text/plain", ...documentMime };

function digest(value: unknown) {
  return createHash("sha256").update(value instanceof Uint8Array ? value : JSON.stringify(value)).digest("base64url");
}

function replace(format: Format, bytes: Uint8Array, find: string, replacement: string) {
  if (format !== "text") return updateDocument(format, bytes, find, replacement);
  let before: string;
  try {
    before = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    throw new GraphError("provider_error");
  }
  const start = before.indexOf(find);
  if (start < 0 || start !== before.lastIndexOf(find) || /\p{Cc}/u.test(before.replaceAll(/[\t\n\r]/g, ""))) {
    throw new GraphError("invalid_arguments");
  }
  return new TextEncoder().encode(before.slice(0, start) + replacement + before.slice(start + find.length));
}

function compile(action: DocumentChangeSpec["documentAction"]) {
  const [format, en, es, ja] = actions[action];
  const create = action.endsWith(".create");
  const op = "files." + action;
  const limit = format === "text" ? 8192 : documentByteLimit;
  const schema = create ? z.strictObject({ ...refs, name: fileName(format), text }) :
    z.strictObject({ ...refs, find: text, replacement: text });
  const args = z.toJSONSchema(schema);
  const fields = create ? ["name", "text"] : ["find", "replacement"];
  const example = Object.freeze({ driveId: referenceExample, driveItemId: referenceExample,
    ...(create ? { name: "Notes." + (format === "text" ? "txt" : format), text: "Draft" } :
      { find: "Draft", replacement: "Final" }) });
  const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const params = Object.keys(example).map(k => k + ":string").join(",");
  const operation = Object.freeze({ op, right: op, effect: "write" as const,
    topic: format === "text" ? "files.drive" : "files.document", source: "Files", label: Object.freeze({ en, es, ja }),
    terms: [en, es, ja, format].join(" "), example, args, result, signature: op + "(" + params + ") -> " + result });
  const content = { text: textRange, docx: docxDocument, pptx: pptxDocument }[format];
  const required = create ? [itemGet.right] : [itemGet.right, content.right];
  const requiresRights = Object.freeze(required.map(r => r.id));
  const operationId = create ? "v1.0:api/driveitem-put-content.md#PUT /drives/{}/items/{}:/{}:/content" : "drives.UpdateItemsContent";
  const base = { method: "GET", role: "preflight", consumer: operationId, authority: op, target: "drives",
    effect: "read", scope: "Files.Read", paging: "single" } as const;
  const preflights = Object.freeze([
    Object.freeze({ ...base, id: op + ".preflight", version: "v1.0" as const, path: itemPath,
      operationId: "drives.GetItems", documentation: "driveitem-get", projection: JSON.stringify(select),
      preconditions: JSON.stringify({ ids, select: true, business: true, unshared: true, repeatAfterContent: !create }) }),
    ...(!create ? [Object.freeze({ ...base, id: op + ".preflight2", version: "beta" as const, path: itemPath + "/contentStream",
      operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
      projection: JSON.stringify({ format, limit, accept: mime[format] }),
      preconditions: JSON.stringify({ ids, fileEvidence: true, range: format === "text" }) })] : []),
  ]);
  const transport = Object.freeze({ id: op, authority: op, version: "v1.0" as const, target: "drives",
    method: "PUT" as const, path: itemPath + (create ? ":/{name}:/content" : "/content"), operationId,
    documentation: "driveitem-put-content", scope, paging: "single", effect: "write" as const, role: "change" as const,
    projection: JSON.stringify(select),
    preconditions: JSON.stringify({ args, ids: create ? { ...ids, name: "name" } : ids, consumes, fields, format, limit,
      guard: create ? "fail" : "etag", condition: create ? "@microsoft.graph.conflictBehavior=fail" : "If-Match",
      contentType: mime[format], status: create ? 201 : 200, requiresRights, preflights }),
  });
  const consequence = create ? "Create one new file in this folder. An existing name must stop the upload." :
    "Replace the entire file after one literal text edit. Unsaved changes are not included. A concurrent edit may be lost if the service ignores the version condition." +
      (format === "text" ? "" : " The Office package is rebuilt and layout may change.");
  const guidance = Object.freeze({
    consequence: consequence + " Anyone with access to the folder may see the result.",
    changed: "Check the folder, name and latest version in OneDrive before requesting a fresh review.",
    reconcile: "Check the file name, contents and version history in OneDrive. Do not repeat the upload while its outcome is uncertain.",
  });
  const limits = digest([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, effect: "write" as const, revision: "1", label: en, scopes: Object.freeze([scope]),
    limits, description: en + " in your own business drive. " + consequence });
  return { operation, transport, right, requiresRights, guidance, preflights, required, schema, create, format, limit };
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

export function defineDocumentChange(spec: DocumentChangeSpec) {
  check(Object.keys(spec).length === 1 && Object.hasOwn(spec, "documentAction") &&
    typeof spec.documentAction === "string" && Object.hasOwn(actions, spec.documentAction));
  const { operation, transport, right, requiresRights, guidance, preflights, required, schema, create, format, limit } =
    compile(spec.documentAction);

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      for (const expected of [right, ...required]) {
        check(grant.rights.some(r => r.id === expected.id && r.revision === expected.revision &&
          r.effect === expected.effect && r.limits === expected.limits && r.scopes.length === 1 && r.scopes[0] === expected.scopes[0]));
      }
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success || ("find" in parsed.data && parsed.data.find === parsed.data.replacement)) throw new GraphError("invalid_arguments");
    const args = parsed.data;
    const refs = { driveId: args.driveId, driveItemId: args.driveItemId };
    let prepared = false;
    let reviewing = false;
    let state: { approved: string; url: string; bytes: Uint8Array; expected: Parameters<typeof outcome>[1]; recheck(): void } | undefined;

    async function inspect(): Promise<EffectReview> {
      const proof = await reader.resolveChange(grant, consumes, refs);
      function recheck() {
        authorize();
        proof.recheck();
      }
      recheck();
      const resolved = targetIds.safeParse(proof.args);
      check(resolved.success && proof.business.has("driveId"));
      const { driveId: drive, driveItemId: id } = resolved.data;
      const tenant = grant.identity.tid;
      const stamp = proof.files.get("driveItemId");
      check(create ? !stamp : stamp && stamp.kind === format && stamp.size <= limit);
      const path = "/drives/" + encodeURIComponent(drive) + "/items/" + encodeURIComponent(id);
      const itemUrl = "https://graph.microsoft.com/v1.0" + path;
      const metadata = new URL(itemUrl);
      metadata.searchParams.set("$select", select.join(","));
      const deadline = AbortSignal.timeout(12_000);
      function get<T>(url: string, accept: string, parse: (response: Response, signal: AbortSignal) => Promise<T>, range?: string) {
        return grant.dispatch(right.id, bearer => {
          recheck();
          const controller = new AbortController();
          const signal = AbortSignal.any([controller.signal, deadline]);
          const request = new Request(url, { redirect: "manual", signal, headers: {
            Authorization: "Bearer " + bearer, Accept: accept, ...(range && { Range: range }),
          } });
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            signal.throwIfAborted();
            const data = await parse(await send(request, throttle), signal);
            signal.throwIfAborted();
            recheck();
            return data;
          });
        });
      }
      const read = () => get(metadata.href, "application/json", response => graphObject(response, 200));
      const data = await read();
      const item = inspectItem(data, tenant, drive);
      check(item.id === id);
      let bytes: Uint8Array;
      let name: string;
      let url: string;
      let source: { cTag: string; size: number; sha256: string } | undefined;
      if ("name" in args) {
        check(create && object(data.folder) && data.file == null);
        name = args.name;
        bytes = format === "text" ? new TextEncoder().encode(args.text) : createDocument(format, args.text);
        url = itemUrl + ":/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=fail";
      } else {
        check(!create && stamp && fileEvidence(data, tenant)?.digest === stamp.digest && typeof data.cTag === "string");
        name = item.name;
        const extent = "0-" + (stamp.size - 1);
        const before = await get("https://graph.microsoft.com/beta" + path + "/contentStream", mime[format],
          (response, signal) => format === "text" ? readBytes(response, { accept: [mime.text], length: stamp.size,
            limit, range: "bytes " + extent + "/" + stamp.size }, signal, recheck) : readFileBytes(response, stamp, signal, recheck),
          format === "text" ? "bytes=" + extent : undefined);
        const after = await read();
        inspectItem(after, tenant, drive);
        check(fileEvidence(after, tenant)?.digest === stamp.digest);
        source = { cTag: data.cTag, size: before.length, sha256: digest(before) };
        bytes = replace(format, before, args.find, args.replacement);
        url = itemUrl + "/content";
      }
      if (bytes.length > limit) throw new GraphError("too_large");
      deadline.throwIfAborted();
      recheck();
      const output = { name, size: bytes.length, sha256: digest(bytes) };
      const fields = { Drive: drive, Site: item.siteId, "Parent ID": item.parentId,
        [create ? "Folder" : "File"]: item.name, "Item ID": id, Version: item.eTag,
        ...(source && { "Current SHA-256": source.sha256 }), ...("name" in args ?
          { "New file": name, Text: args.text } : { Find: args.find, Replacement: args.replacement }),
        "New size in bytes": String(output.size), "New SHA-256": output.sha256 };
      const review: EffectReview = { title: right.label, target: digest(["files.drive", drive]), expiresAt: proof.expiresAt,
        fields: Object.entries(fields).map(([label, value]) => ({ label, value })),
        preconditions: { drive, item, ...(source && { source }), output, format, operationId: transport.operationId } };
      state = { approved: JSON.stringify(review), url, bytes, recheck, expected: {
        item, tenant, drive, format, name, create, size: bytes.length, cTag: source?.cTag,
      } };
      return structuredClone(review);
    }

    async function review() {
      authorize();
      check(!prepared && !reviewing);
      state = undefined;
      reviewing = true;
      try { return await inspect(); } finally { reviewing = false; }
    }
    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      check(!prepared && step && step.approved === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      const request = new Request(step.url, { method: "PUT", redirect: "manual", body: step.bytes,
        signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
        headers: { Authorization: "Bearer " + bearer, Accept: "application/json", "Content-Type": mime[format],
          ...(!create && { "If-Match": step.expected.item.eTag }) } });
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const result = await outcome(await send(request, throttle), step.expected);
          step.recheck();
          return result;
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: right.id, args: structuredClone(args), transportRevision: right.limits,
      lock: digest(["files.drive", refs.driveId]), review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, plan, requiresProof: true });
}
