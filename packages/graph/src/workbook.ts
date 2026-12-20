import { createHash } from "node:crypto";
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
const version = "v1.0";

export function workbookHelpers(consumer: string, authority: string) {
  return routes.map(route => ({
    ...route, consumer, authority, scope, version,
    operationId: version + ":api/" + route.documentation + ".md#" + route.method + " " +
      route.path.replace("{driveItem-id}", "{}"),
  }));
}

export type WorkbookCall = {
  method: "GET" | "POST"; url: string; body?: string; status: 200 | 201 | 204; session?: string; deadline: number;
};

// The default-drive item GET is only attempted with a reference from an existing
// owned business drive and an item snapshot. Never look up a bare /me/drive.
export async function readWorkbook(url: string, proof: Awaited<ReturnType<typeof resolveReferences>> | undefined,
  send: (call: WorkbookCall) => Promise<Record<string, unknown>>) {
  const snapshot = proof?.workbooks.get("driveItemId");
  const id = proof?.args.driveItemId;
  if (!snapshot || !proof?.business.has("driveId") || typeof id !== "string" ||
      !identifiers.driveItemId.safeParse(id).success) throw new GraphError("invalid_arguments");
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
  if (!url.startsWith(endpoint(item) + "/workbook/")) throw new GraphError("invalid_arguments");
  const before = await check();
  const opened = await send({ url: endpoint(begin.path), deadline, method: begin.method,
    body: JSON.stringify(begin.body), status: 201 });
  const session = opened.id;
  if (typeof session !== "string" || !/^[A-Za-z0-9_./~+=:%&-]{1,2048}$/.test(session)) throw new GraphError("provider_error");
  let data;
  try {
    if (opened.persistChanges !== false || Object.hasOwn(opened, "@odata.nextLink")) throw new GraphError("provider_error");
    data = await send({ url, deadline, method: "GET", status: 200, session });
    if (Object.hasOwn(data, "@odata.nextLink") || JSON.stringify(data).includes(session)) throw new GraphError("provider_error");
  } finally {
    // A block, expiry, cancellation or revocation also stops close. In that case
    // the non-persistent session expires without saving its temporary copy.
    await send({ url: endpoint(end.path), deadline, method: end.method, status: 204, session });
  }
  if (await check() !== before) throw new GraphError("provider_error");
  return data;
}
