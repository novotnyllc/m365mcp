import { z } from "zod";
import { fileChecks, fileEvidence, fileRealm, rootEvidence, type VerifiedParent } from "../file-evidence.ts";
import { documentMime } from "../documents.ts";
import { GraphError, object } from "../mail.ts";
import { identifiers } from "../projection.ts";
import { graphObject } from "../transport.ts";

export type Format = "text" | "docx" | "pptx";
type UploadFormat = Format | "xlsx";
export const select = Object.freeze([...fileChecks]);
export const targetIds = z.strictObject({ driveId: identifiers.driveId, driveItemId: identifiers.driveItemId });

export function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

// Reject ambiguous names and path syntax, including encoded separators,
// alternate extensions, device names and names OneDrive treats specially.
export function fileName(format: UploadFormat) {
  const extension = format === "text" ? "txt" : format;
  return z.string().regex(new RegExp("^[A-Za-z0-9](?:[A-Za-z0-9 _-]{0,78}[A-Za-z0-9_-])?\\." + extension + "$"))
    .regex(/^(?!(?:con|prn|aux|nul|com[0-9]|lpt[0-9])\.)/i).regex(/^(?!.*_vti_)/i);
}

function displayName(name: unknown): asserts name is string {
  check(typeof name === "string" && name.length > 0 && name.length <= 255 && name === name.trim() &&
    !name.startsWith("~") && !name.endsWith(".") && !/[/\\*<>?:|#%"\p{Cc}\p{Cs}\p{Cf}\u2028\u2029]/u.test(name));
}

// itemReference.path is an encoded breadcrumb relative to the verified drive.
// Decode each segment once for review only. Never use it to address a request.
function parentPath(parent: Record<string, unknown>, drive: string) {
  const path = parent.path;
  check(typeof path === "string" && path.length <= 8192 && parent.shareId == null &&
    (parent.driveType == null || parent.driveType === "business"));
  const root = path.startsWith("/drive/root:") ? "/drive/root:" : "/drives/" + drive + "/root:";
  check(path.startsWith(root));
  const suffix = path.slice(root.length);
  if (!suffix || suffix === "/") return "/";
  check(suffix.startsWith("/"));
  const parts = suffix.slice(1).split("/").map(part => {
    check(/^[a-zA-Z0-9._~!$&'()+,;=@%-]+$/.test(part));
    let name;
    try { name = decodeURIComponent(part); } catch { throw new GraphError("unavailable"); }
    displayName(name);
    return name;
  });
  check(parent.name == null || parent.name === parts.at(-1));
  const decoded = "/" + parts.join("/");
  check(decoded.length <= 400);
  return decoded;
}

export function inspectItem(data: Record<string, unknown>, tenant: string, drive: string, expected?: VerifiedParent) {
  const { id, name, eTag, parentReference: parent, sharepointIds: ids } = data;
  check(!Object.hasOwn(data, "@odata.nextLink") &&
    ["root", "remoteItem", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle",
      "audio", "video", "image", "photo", "package"].every(key => data[key] == null));
  displayName(name);
  check(typeof id === "string" && identifiers.driveItemId.safeParse(id).success &&
    typeof eTag === "string" && /^"[!#-~]{1,512}"$/.test(eTag));
  check(object(parent) && parent.driveId === drive && typeof parent.id === "string" && parent.id !== id &&
    identifiers.driveItemId.safeParse(parent.id).success && object(ids));
  const realm = fileRealm(data, tenant, expected);
  check(realm);
  return { root: false as const, id, name, eTag, parentId: parent.id, parentPath: parentPath(parent, drive),
    site: identifiers.guid.safeParse(parent.siteId).success ? null : parent.siteId ?? null, ...realm };
}

export function inspectRoot(data: Record<string, unknown>, tenant: string, drive: string, stamp: string) {
  const realm = fileRealm(data, tenant);
  check(realm && typeof data.id === "string" && object(data.parentReference) && data.parentReference.path == null &&
    !("@odata.deltaLink" in data) && rootEvidence(data, tenant, drive) === stamp);
  return { root: true as const, id: data.id, name: typeof data.name === "string" ? data.name : null,
    site: data.parentReference.siteId ?? null, ...realm };
}

type Destination = ReturnType<typeof inspectItem> | ReturnType<typeof inspectRoot>;

export function folderPath(item: Destination, create: boolean) {
  if (item.root) {
    check(create);
    return "/";
  }
  if (!create) return item.parentPath;
  const path = (item.parentPath === "/" ? "" : item.parentPath) + "/" + item.name;
  check(path.length <= 400);
  return path;
}

export type Expected = {
  item: Destination; drive: string; format: UploadFormat; tenant: string;
  name: string; size: number; create: boolean; cTag?: string;
  copySourceId?: string;
  home?: { root: ReturnType<typeof inspectRoot>; subject: string };
};

// A successful PUT can omit sharepointIds entirely. The bare site GUID
// corroborates a previously authorized location. Never supply missing IDs
// to fileRealm or fileEvidence. Only a fresh GET can prove the saved realm.
export function checkSparseReceipt(data: Record<string, unknown>, expected: {
  drive: string; parentId: string; path: string; siteId: string; format: UploadFormat;
}) {
  const parent = data.parentReference;
  check(!("sharepointIds" in data) && object(parent) && parent.driveId === expected.drive &&
    parent.id === expected.parentId && parentPath(parent, expected.drive) === expected.path &&
    typeof parent.siteId === "string" && identifiers.guid.safeParse(parent.siteId).success &&
    parent.siteId.toLowerCase() === expected.siteId &&
    typeof data.eTag === "string" && /^"[!#-~]{1,512}"$/.test(data.eTag) &&
    typeof data.cTag === "string" && /^[^\p{Cc}\p{Cs}]{1,512}$/u.test(data.cTag) &&
    object(data.file) && data.file.mimeType === (expected.format === "text" ? "text/plain" : documentMime[expected.format]));
}

// The minimum receipt identifies the exact item, name, size and file facet.
// For a TXT update the reviewed item already pins its drive, parent, realm
// and old versions. Check every supplied field before allowing one GET.
export function uploadReceipt(data: Record<string, unknown>, expected: Expected) {
  const { item, drive, name, size, format, create } = expected;
  check(format !== "xlsx" || create && item.root && expected.home);
  check(create || !item.root && (expected.home || format === "text") && data.id === item.id &&
    data.eTag !== item.eTag && data.cTag !== expected.cTag);
  const parentId = item.root || create ? item.id : item.parentId;
  const { id, file, parentReference: parent, sharepointIds: ids } = data;
  check(typeof id === "string" && identifiers.driveItemId.safeParse(id).success && id !== parentId &&
    name === data.name && size === data.size && object(file) &&
    !Object.hasOwn(data, "@odata.nextLink") &&
    ["remoteItem", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle",
      "audio", "video", "image", "photo", "package", "root", "folder"].every(key => data[key] == null));
  if ("eTag" in data) check(typeof data.eTag === "string" && /^"[!#-~]{1,512}"$/.test(data.eTag));
  if ("cTag" in data) check(typeof data.cTag === "string" && /^[^\p{Cc}\p{Cs}]{1,512}$/u.test(data.cTag));
  if ("mimeType" in file) check(file.mimeType === (format === "text" ? "text/plain" : documentMime[format]));
  if ("sharepointIds" in data) {
    check(object(ids));
    for (const key of ["siteId", "tenantId", "webId", "listId"] as const) {
      const value = ids[key];
      if (key in ids) check(typeof value === "string" && value.toLowerCase() === item[key]);
    }
  }
  if ("parentReference" in data) {
    check(object(parent) && parent.shareId == null && (parent.driveType == null || parent.driveType === "business"));
    if (!item.root && "name" in parent) {
      if (create) check(parent.name === item.name);
      else if (item.parentPath !== "/") check(parent.name === item.parentPath.split("/").at(-1));
    }
    if ("driveId" in parent) check(parent.driveId === drive);
    if ("id" in parent) check(parent.id === parentId);
    if ("path" in parent) check(parentPath(parent, drive) === folderPath(item, create));
    if (identifiers.guid.safeParse(parent.siteId).success) {
      if (!create || expected.home) check(typeof parent.siteId === "string" && parent.siteId.toLowerCase() === item.siteId);
      else if ("sharepointIds" in data) check(fileRealm(data, expected.tenant, { driveId: drive, parentId }));
      else {
        check(item.root);
        checkSparseReceipt(data, { drive, parentId, siteId: item.siteId, path: folderPath(item, create), format });
      }
    } else if (parent.siteId != null) {
      const parsed = identifiers.siteId.safeParse(parent.siteId);
      check(parsed.success && parsed.data.toLowerCase().endsWith("," + item.siteId + "," + item.webId) &&
        (item.site === null || item.site === parsed.data));
    }
  }
  return id;
}

export function responseTag(response: Response, data: Record<string, unknown>) {
  const tags = [data.eTag];
  if (response.headers.has("etag")) tags.push(response.headers.get("etag"));
  if ("@odata.etag" in data) tags.push(data["@odata.etag"]);
  const tag = tags.find(value => value !== undefined);
  check(tags.every(value => value === undefined || value === tag && typeof value === "string" && /^"[!#-~]{1,512}"$/.test(value)));
  return tag;
}

export async function savedMetadata(response: Response, status: number) {
  const data = await graphObject(response, status);
  check(responseTag(response, data) === data.eTag);
  return data;
}

export async function outcome(response: Response, expected: Expected,
  getSaved: (id: string) => Promise<Record<string, unknown>>) {
  const status = expected.create ? 201 : 200;
  if (response.status !== status || response.redirected) {
    void response.body?.cancel().catch(() => {});
    if (!response.redirected) {
      if ([404, 409, 410, 412, 423].includes(response.status)) return { status: "Rejected", conflict: true } as const;
      if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" } as const;
    }
    return { status: "Unknown" } as const;
  }
  let data = await graphObject(response, status);
  const { item, tenant, drive, size, format, name, create } = expected;
  const textUpdate = !create && !item.root && format === "text";
  const tag = responseTag(response, data);
  check(textUpdate ? tag !== item.eTag : tag === data.eTag);
  const bound = create ? { driveId: drive, parentId: item.id } :
    textUpdate ? { driveId: drive, parentId: item.parentId } : undefined;
  if (create || textUpdate) {
    const id = uploadReceipt(data, expected);
    const parent = data.parentReference;
    // A GET can complete missing evidence, never override contradictory evidence.
    if (!object(parent) || !parent.id || !parent.driveId || !parent.path || !fileRealm(data, tenant, bound) ||
        !data.eTag || !data.cTag || !fileEvidence(data, tenant, bound)) {
      const saved = await getSaved(id);
      check(saved.id === id && (tag === undefined || tag === saved.eTag) &&
        (!("cTag" in data) || data.cTag === saved.cTag));
      if (object(parent) && parent.siteId != null && object(saved.parentReference) && saved.parentReference.siteId != null) {
        check(parent.siteId === saved.parentReference.siteId);
      }
      data = saved;
    }
  }
  const saved = inspectItem(data, tenant, drive, bound);
  check(saved.name === name && data.size === size && fileEvidence(data, tenant, bound)?.kind === format &&
    saved.siteId === item.siteId && saved.webId === item.webId && saved.listId === item.listId &&
    (item.site === null || saved.site === null || saved.site === item.site) && saved.parentPath === folderPath(item, create));
  if (create) check(saved.parentId === item.id);
  else check(!item.root && saved.id === item.id && saved.parentId === item.parentId &&
    saved.eTag !== item.eTag && data.cTag !== expected.cTag);
  // Never release a raw item ID or provider-supplied links as a new reference.
  return { status: "Completed" } as const;
}
