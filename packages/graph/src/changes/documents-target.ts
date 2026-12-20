import { z } from "zod";
import { fileChecks, fileEvidence } from "../file-evidence.ts";
import { GraphError, object } from "../mail.ts";
import { identifiers } from "../projection.ts";
import { graphObject } from "../transport.ts";

export type Format = "text" | "docx" | "pptx";
export const select = Object.freeze([...fileChecks, "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle"]);
export const targetIds = z.strictObject({ driveId: identifiers.driveId, driveItemId: identifiers.driveItemId });

export function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

// Reject ambiguous names and path syntax, including encoded separators,
// alternate extensions, device names and names OneDrive treats specially.
export function fileName(format: Format) {
  const extension = format === "text" ? "txt" : format;
  return z.string().regex(new RegExp("^[A-Za-z0-9](?:[A-Za-z0-9 _-]{0,78}[A-Za-z0-9_-])?\\." + extension + "$"))
    .regex(/^(?!(?:con|prn|aux|nul|com[0-9]|lpt[0-9])\.)/i).regex(/^(?!.*_vti_)/i);
}

export function inspectItem(data: Record<string, unknown>, tenant: string, drive: string) {
  const { id, name, eTag, parentReference: parent, sharepointIds: ids } = data;
  check(!Object.hasOwn(data, "@odata.nextLink") &&
    ["remoteItem", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle",
      "audio", "video", "image", "photo", "package"].every(key => data[key] == null));
  check(typeof id === "string" && identifiers.driveItemId.safeParse(id).success &&
    typeof name === "string" && /^[^/\\\p{Cc}\p{Cs}\p{Cf}\u2028\u2029]{1,255}$/u.test(name) &&
    typeof eTag === "string" && /^"[!#-~]{1,512}"$/.test(eTag));
  check(object(parent) && parent.driveId === drive && typeof parent.id === "string" && parent.id !== id &&
    identifiers.driveItemId.safeParse(parent.id).success && object(ids));
  const siteIds = z.object({ tenantId: identifiers.guid, siteId: identifiers.guid, webId: identifiers.guid,
    listId: identifiers.guid }).safeParse(ids);
  check(siteIds.success && siteIds.data.tenantId.toLowerCase() === tenant.toLowerCase());
  const { tenantId, siteId, webId, listId } = siteIds.data;
  if (parent.siteId != null) {
    const parsed = identifiers.siteId.safeParse(parent.siteId);
    check(parsed.success && parsed.data.toLowerCase().endsWith(("," + siteId + "," + webId).toLowerCase()));
  }
  return { id, name, eTag, parentId: parent.id, site: parent.siteId ?? null, tenantId, siteId, webId, listId };
}

type Expected = {
  item: ReturnType<typeof inspectItem>; drive: string; format: Format; tenant: string;
  name: string; size: number; create: boolean; cTag?: string;
};

export async function outcome(response: Response, expected: Expected) {
  const status = expected.create ? 201 : 200;
  if (response.status !== status || response.redirected) {
    void response.body?.cancel().catch(() => {});
    if (!response.redirected) {
      if ([404, 409, 410, 412, 423].includes(response.status)) return { status: "Rejected", conflict: true } as const;
      if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" } as const;
    }
    return { status: "Unknown" } as const;
  }
  const data = await graphObject(response, status);
  const { item, tenant, drive, size, format, name, create } = expected;
  const saved = inspectItem(data, tenant, drive);
  check(saved.name === name && data.size === size && fileEvidence(data, tenant)?.kind === format &&
    saved.siteId === item.siteId && saved.webId === item.webId && saved.listId === item.listId &&
    saved.site === item.site && (create ? saved.parentId === item.id :
      saved.id === item.id && saved.parentId === item.parentId && saved.eTag !== item.eTag && data.cTag !== expected.cTag));
  // Never release a raw item ID or provider-supplied links as a new reference.
  return { status: "Completed" } as const;
}
