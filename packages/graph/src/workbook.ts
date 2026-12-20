import { driveItem } from "./workbook-drive.ts";
import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { booleanFunctions } from "./boolean-functions.ts";
import { dateFunctions } from "./date-functions.ts";
import { numericFunctions } from "./numeric-functions.ts";
import { textFunctions } from "./text-functions.ts";
import type { resolveReferences } from "./references.ts";
import { GraphError, object } from "./mail.ts";
import { checkNamedFile, rootChecks } from "./file-evidence.ts";
import { namedRoot } from "./root-name.ts";
import { identifiers } from "./projection.ts";

const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export const workbookFields = ["id", "name", "file", "folder", "remoteItem", "parentReference", "eTag", "package"] as const;

// Issued only for a local, versioned file. The reference carries no name, MIME,
// folder ID or version in the clear. Other file types remain ordinary Files items.
export function workbookDigest(row: unknown) {
  if (!object(row) || row.remoteItem != null || row.folder != null || row.package != null || !object(row.file) ||
      row.file.mimeType !== mime || typeof row.name !== "string" ||
      !/^[^/\\\p{Cc}\p{Cs}]{1,255}\.xlsx$/iu.test(row.name) ||
      typeof row.eTag !== "string" || !/^[^\p{Cc}\p{Cs}]{1,512}$/u.test(row.eTag) ||
      !identifiers.driveItemId.safeParse(row.id).success || !object(row.parentReference) ||
      !identifiers.driveId.safeParse(row.parentReference.driveId).success ||
      !identifiers.driveItemId.safeParse(row.parentReference.id).success) return;
  return createHash("sha256").update(JSON.stringify([row.parentReference.driveId, row.parentReference.id,
    row.id, row.name, row.eTag])).digest("base64url");
}

const item = "/me/drive/items/{driveItem-id}";
const routes = [
  { method: "GET", path: item, documentation: "driveitem-get", body: null },
  { method: "POST", path: item + "/workbook/createSession", documentation: "workbook-createsession",
    body: { persistChanges: false } },
  { method: "POST", path: item + "/workbook/closeSession", documentation: "workbook-closesession", body: null },
] as const;
const scope = "Files.ReadWrite";
type Version = ReadSpec["version"];

export function workbookHelpers(consumer: string, authority: string, version: Version = "v1.0") {
  return routes.map(route => ({
    ...route, consumer, authority, scope, version,
    operationId: version + ":api/" + route.documentation + ".md#" + route.method + " " +
      route.path.replace("{driveItem-id}", "{}"),
  }));
}

// The metadata leaves function parameters untyped. Only these reviewed scalar
// signatures are accepted, at full arity and without ranges or expressions.
type Leaf = "boolean" | "number" | "text";
type Result = "boolean" | "number" | "string";
type Signature = { keys: readonly string[]; input: (key: string) => Leaf; output: Result; local: (key: string) => string };
const same = (key: string) => key;
function signature(name: string): Signature | undefined {
  const written = Object.hasOwn(textFunctions, name) ? textFunctions[name] : undefined;
  if (written) {
    const { keys, text, result } = written;
    return { keys, input: key => text.includes(key) ? "text" : "number", output: result === "text" ? "string" : result, local: same };
  }
  const dated = Object.hasOwn(dateFunctions, name) ? dateFunctions[name] : undefined;
  if (dated) {
    // The days360 flag is named method on the wire, a name no caller argument may carry.
    // This one function takes it as european instead, and no other name is translated.
    return { keys: dated, input: key => ["calcMethod", "method"].includes(key) ? "boolean" : "number", output: "number",
      local: name === "days360" ? key => key === "method" ? "european" : key : same };
  }
  const flags = Object.hasOwn(booleanFunctions, name);
  const keys = flags ? booleanFunctions[name] : Object.hasOwn(numericFunctions, name) && numericFunctions[name];
  if (!keys) return;
  return { keys, input: key => flags && ["logical", "cumulative", "noSwitch"].includes(key) ? "boolean" : "number",
    output: ["not", "isEven", "isOdd"].includes(name) ? "boolean" : "number", local: same };
}

// Text is only ever sent as a function argument, never as cell content. Text that a
// spreadsheet could read as the start of a formula is still refused before any request,
// which also refuses harmless text such as a leading minus sign.
function checkArguments(body: string, pin: Signature) {
  let sent: unknown;
  try { sent = JSON.parse(body); } catch { throw new GraphError("invalid_arguments"); }
  if (!object(sent) || Object.keys(sent).length !== pin.keys.length) throw new GraphError("invalid_arguments");
  for (const key of pin.keys) {
    const value = Object.hasOwn(sent, key) ? sent[key] : undefined;
    const leaf = pin.input(key);
    if (leaf === "number" ? typeof value !== "number" || !Number.isFinite(value) :
      leaf === "boolean" ? typeof value !== "boolean" :
        typeof value !== "string" || !value.length || /^\s*[=+\-@＝＋－＠]/u.test(value)) throw new GraphError("invalid_arguments");
  }
}

export function validateCalculation(spec: Extract<ReadSpec, { method: "POST" }>) {
  const name = spec.path.split("/").at(-1);
  const pin = name && signature(name);
  // A calculator on a listed drive keeps its own route, name and source operation. Everything else is pinned alike.
  const byDrive = spec.target === "drives";
  const path = (byDrive ? driveItem : item) + "/workbook/functions/" + name;
  const { value, error } = spec.fields;
  if (!pin || spec.version !== "v1.0" || spec.path !== path ||
      spec.op !== (byDrive ? "excel.drive.functions." : "excel.functions.") + name ||
      spec.operationId !== (byDrive ? "drives.drive.items.driveItem.workbook.functions." + name :
        "v1.0:resources/workbook.md#POST " + path.replace("{driveItem-id}", "{}")) ||
      spec.documentation !== "workbook" || spec.paging !== "single" || spec.produces || spec.schedule !== undefined ||
      spec.sideEffectFree !== "Evaluate only explicit scalar arguments in a non-persistent workbook session." ||
      Object.keys(spec.body).length !== pin.keys.length ||
      !pin.keys.every(key => spec.body[key] === pin.local(key) && spec.args?.[pin.local(key)] === pin.input(key)) ||
      Object.keys(spec.fields).length !== 2 || !object(value) || !object(error) ||
      Object.keys(value).length !== 1 || !("nullable" in value) || value.nullable !== pin.output ||
      Object.keys(error).length !== 1 || !("nullable" in error) || error.nullable !== "string") throw new Error("Invalid workbook function");
}

export function calculationResult(data: Record<string, unknown>, result: Result) {
  const { value, error } = data;
  const id = data["@odata.id"];
  const type = data["@odata.type"];
  if (Object.keys(data).some(key => !["value", "error", "@odata.context", "@odata.id", "@odata.type"].includes(key)) ||
      type !== undefined && type !== "#microsoft.graph.workbookFunctionResult" ||
      id !== undefined && (typeof id !== "string" || !/^[^\p{Cc}\p{Cs}]{1,2048}$/u.test(id))) {
    throw new GraphError("provider_error");
  }
  if (error === null && typeof value === result && (result === "boolean" ||
      (typeof value === "string" ? /^[^\p{Cc}\p{Cs}]{0,1024}$/u.test(value) : Number.isFinite(value)))) return { value, error };
  if (value === null && typeof error === "string" && error.length && error.length <= 256) {
    return { value, error: "calculation_failed" };
  }
  throw new GraphError("provider_error");
}

export type WorkbookCall = {
  method: "GET" | "POST"; url: string; body?: string; calculation?: Result; status: 200 | 201 | 204; session?: string; deadline: number;
};

// The default-drive item GET is only attempted with a reference from an existing
// owned business drive and an item snapshot. Never look up a bare /me/drive.
export async function readWorkbook(url: string, proof: Awaited<ReturnType<typeof resolveReferences>> | undefined,
  send: (call: WorkbookCall) => Promise<Record<string, unknown>>, tenant: string, body?: string, version: Version = "v1.0", byDrive = false) {
  const snapshot = proof?.workbooks.get("driveItemId");
  const id = proof?.args.driveItemId;
  if (!snapshot || !proof?.business.has("driveId") || typeof id !== "string" ||
      !identifiers.driveItemId.safeParse(id).success) throw new GraphError("invalid_arguments");
  // A child handle from an older version cannot be paired with a fresh item
  // handle for the same drive and ID after a replacement or move.
  for (const key of ["worksheetId", "tableId", "nameRef", "chartRef", "commentId", "taskId"]) {
    if (Object.hasOwn(proof.args, key) && proof.workbooks.get(key) !== snapshot) throw new GraphError("invalid_arguments");
  }
  const drive = proof.args.driveId;
  if (byDrive && (version !== "v1.0" || typeof drive !== "string" ||
      !identifiers.driveId.safeParse(drive).success)) throw new GraphError("invalid_arguments");
  const base = byDrive ? driveItem.replace("{drive-id}", encodeURIComponent(String(drive))) : item;
  const endpoint = (path: string) => "https://graph.microsoft.com/" + version +
    base.replace("{driveItem-id}", encodeURIComponent(id)) + path.slice(item.length);
  // A sheet from a name lookup cannot broaden any other workbook read,
  // even when paired with an independently listed handle for the same file.
  const named = proof.ancestors.some(issuer => issuer.id === namedRoot);
  if (named && (byDrive || version !== "v1.0" || url.split("?")[0] !== endpoint(item + "/workbook/worksheets") ||
      proof.files.get("driveItemId")?.kind !== "xlsx")) throw new GraphError("invalid_arguments");
  const [metadata, begin, end] = routes;
  const deadline = Date.now() + 12_000;
  const check = async () => {
    const target = new URL(endpoint(metadata.path));
    target.searchParams.set("$select", (named ? rootChecks : [...workbookFields, "cTag"]).join(","));
    const current = await send({ url: target.href, deadline, method: metadata.method, status: 200 });
    if (named) checkNamedFile(current, tenant, proof.args, proof.files.get("driveItemId"));
    if (current.id !== id || !object(current.parentReference) || current.parentReference.driveId !== proof.args.driveId ||
      workbookDigest(current) !== snapshot || typeof current.cTag !== "string" || !current.cTag || current.cTag.length > 512 ||
      Object.hasOwn(current, "@odata.nextLink")) throw new GraphError("provider_error");
    return current.cTag;
  };
  const root = endpoint(item) + "/workbook/";
  const functions = root + "functions/";
  const pin = url.startsWith(functions) ? signature(url.slice(functions.length)) : undefined;
  const calculation = pin?.output;
  if (!url.startsWith(root) || (body === undefined ? url.startsWith(functions) : !calculation || version !== "v1.0")) {
    throw new GraphError("invalid_arguments");
  }
  if (body !== undefined && pin) checkArguments(body, pin);
  const before = await check();
  const opened = await send({ url: endpoint(begin.path), deadline, method: begin.method,
    body: JSON.stringify(begin.body), status: 201 });
  const session = opened.id;
  if (typeof session !== "string" || !/^[A-Za-z0-9_./~+=:%&-]{1,2048}$/.test(session)) throw new GraphError("provider_error");
  let data;
  try {
    if (opened.persistChanges !== false || Object.hasOwn(opened, "@odata.nextLink")) throw new GraphError("provider_error");
    data = await send(body === undefined ? { url, deadline, method: "GET", status: 200, session } :
      { url, deadline, method: "POST", status: 200, session, body, calculation });
    if (Object.hasOwn(data, "@odata.nextLink") || JSON.stringify(data).includes(session)) throw new GraphError("provider_error");
  } finally {
    // A block, expiry, cancellation or revocation also stops close. In that case
    // the non-persistent session expires without saving its temporary copy.
    await send({ url: endpoint(end.path), deadline, method: end.method, status: 204, session });
  }
  if (await check() !== before) throw new GraphError("provider_error");
  return data;
}
