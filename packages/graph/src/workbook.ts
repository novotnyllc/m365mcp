import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { numericFunctions } from "./numeric-functions.ts";
import type { resolveReferences } from "./references.ts";
import { GraphError, object } from "./mail.ts";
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

// The metadata leaves function parameters untyped. Bind only reviewed numeric
// functions at full arity, with no caller-selected method, range or expression.
export function validateCalculation(spec: Extract<ReadSpec, { method: "POST" }>) {
  const name = spec.path.split("/").at(-1);
  const keys = name && Object.hasOwn(numericFunctions, name) && numericFunctions[name];
  const path = item + "/workbook/functions/" + name;
  const { value, error } = spec.fields;
  if (!keys || spec.path !== path || spec.op !== "excel.functions." + name ||
      spec.operationId !== "v1.0:resources/workbook.md#POST " + path.replace("{driveItem-id}", "{}") ||
      spec.documentation !== "workbook" || spec.paging !== "single" || spec.produces || spec.schedule !== undefined ||
      spec.sideEffectFree !== "Evaluate only explicit scalar arguments in a non-persistent workbook session." ||
      Object.keys(spec.body).length !== keys.length ||
      !keys.every(key => spec.body[key] === key && spec.args?.[key] === "number") ||
      Object.keys(spec.fields).length !== 2 || !object(value) || !object(error) ||
      Object.keys(value).length !== 1 || !("nullable" in value) || value.nullable !== "number" ||
      Object.keys(error).length !== 1 || !("nullable" in error) || error.nullable !== "string") throw new Error("Invalid workbook function");
}

export function calculationResult(data: Record<string, unknown>) {
  const { value, error } = data;
  const id = data["@odata.id"];
  const type = data["@odata.type"];
  if (Object.keys(data).some(key => !["value", "error", "@odata.context", "@odata.id", "@odata.type"].includes(key)) ||
      type !== undefined && type !== "#microsoft.graph.workbookFunctionResult" ||
      id !== undefined && (typeof id !== "string" || !/^[^\p{Cc}\p{Cs}]{1,2048}$/u.test(id))) {
    throw new GraphError("provider_error");
  }
  if (error === null && typeof value === "number" && Number.isFinite(value)) return { value, error };
  if (value === null && typeof error === "string" && error.length && error.length <= 256) {
    return { value, error: "calculation_failed" };
  }
  throw new GraphError("provider_error");
}

export type WorkbookCall = {
  method: "GET" | "POST"; url: string; body?: string; calculation?: true; status: 200 | 201 | 204; session?: string; deadline: number;
};

// The default-drive item GET is only attempted with a reference from an existing
// owned business drive and an item snapshot. Never look up a bare /me/drive.
export async function readWorkbook(url: string, proof: Awaited<ReturnType<typeof resolveReferences>> | undefined,
  send: (call: WorkbookCall) => Promise<Record<string, unknown>>, body?: string, version: Version = "v1.0") {
  const snapshot = proof?.workbooks.get("driveItemId");
  const id = proof?.args.driveItemId;
  if (!snapshot || !proof?.business.has("driveId") || typeof id !== "string" ||
      !identifiers.driveItemId.safeParse(id).success) throw new GraphError("invalid_arguments");
  // A child handle from an older version cannot be paired with a fresh item
  // handle for the same drive and ID after a replacement or move.
  for (const key of ["worksheetId", "tableId", "nameRef", "chartRef", "commentId", "taskId"]) {
    if (Object.hasOwn(proof.args, key) && proof.workbooks.get(key) !== snapshot) throw new GraphError("invalid_arguments");
  }
  const endpoint = (path: string) => "https://graph.microsoft.com/" + version +
    path.replace("{driveItem-id}", encodeURIComponent(id));
  const [metadata, begin, end] = routes;
  const deadline = Date.now() + 12_000;
  const check = async () => {
    const target = new URL(endpoint(metadata.path));
    target.searchParams.set("$select", [...workbookFields, "cTag"].join(","));
    const current = await send({ url: target.href, deadline, method: metadata.method, status: 200 });
    if (current.id !== id || !object(current.parentReference) || current.parentReference.driveId !== proof.args.driveId ||
      workbookDigest(current) !== snapshot || typeof current.cTag !== "string" || !current.cTag || current.cTag.length > 512 ||
      Object.hasOwn(current, "@odata.nextLink")) throw new GraphError("provider_error");
    return current.cTag;
  };
  const root = endpoint(item) + "/workbook/";
  if (!url.startsWith(root) || version === "beta" && body !== undefined || url.startsWith(root + "functions/") !== (body !== undefined)) {
    throw new GraphError("invalid_arguments");
  }
  const before = await check();
  const opened = await send({ url: endpoint(begin.path), deadline, method: begin.method,
    body: JSON.stringify(begin.body), status: 201 });
  const session = opened.id;
  if (typeof session !== "string" || !/^[A-Za-z0-9_./~+=:%&-]{1,2048}$/.test(session)) throw new GraphError("provider_error");
  let data;
  try {
    if (opened.persistChanges !== false || Object.hasOwn(opened, "@odata.nextLink")) throw new GraphError("provider_error");
    data = await send(body === undefined ? { url, deadline, method: "GET", status: 200, session } :
      { url, deadline, method: "POST", status: 200, session, body, calculation: true });
    if (Object.hasOwn(data, "@odata.nextLink") || JSON.stringify(data).includes(session)) throw new GraphError("provider_error");
  } finally {
    // A block, expiry, cancellation or revocation also stops close. In that case
    // the non-persistent session expires without saving its temporary copy.
    await send({ url: endpoint(end.path), deadline, method: end.method, status: 204, session });
  }
  if (await check() !== before) throw new GraphError("provider_error");
  return data;
}
