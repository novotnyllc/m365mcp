import { timingSafeEqual } from "node:crypto";
import { effectReceipt } from "../effect-receipt.ts";
import { fileEvidence, type FileStamp } from "../file-evidence.ts";
import { object } from "../mail.ts";
import { graphObject } from "../transport.ts";
import { check, inspectItem, responseTag, select, uploadReceipt, type Expected } from "./documents-target.ts";

export const homeSelect = Object.freeze([...select, "createdBy", "lastModifiedBy"]);

export function homeActor(value: unknown, subject: string) {
  return object(value) && object(value.user) && value.user.id === subject;
}

// Only an authenticated home root can establish this location. No folder
// handle, display path or provider-supplied link can replace its authority.
export function homeFile(data: Record<string, unknown>, tenant: string, drive: string,
  home: NonNullable<Expected["home"]>) {
  const { root, subject } = home;
  const bound = { driveId: drive, parentId: root.id };
  const item = inspectItem(data, tenant, drive, bound);
  const stamp = fileEvidence(data, tenant, bound);
  check(stamp && item.parentPath === "/" && object(data.parentReference) &&
    data.parentReference.path === "/drives/" + drive + "/root:" &&
    (data.parentReference.name == null || data.parentReference.name === root.name) &&
    item.siteId === root.siteId && item.webId === root.webId && item.listId === root.listId &&
    (root.site === null || item.site === null || root.site === item.site) &&
    homeActor(data.createdBy, subject) && homeActor(data.lastModifiedBy, subject));
  return { item, stamp };
}

export async function homeOutcome(response: Response, url: string, expected: Expected, bytes: Uint8Array,
  metadata: (id: string) => Promise<Record<string, unknown>>,
  stream: (id: string, stamp: FileStamp) => Promise<Uint8Array>) {
  const { home, tenant, drive, format, name, size, create, item } = expected;
  check(home && item.root === create && !response.headers.has("location"));
  const status = create ? 201 : 200;
  const rejected = await effectReceipt(response, url, status);
  if (rejected) return rejected;
  const receipt = await graphObject(response, status);
  const tag = responseTag(response, receipt);
  const id = uploadReceipt(receipt, expected);
  if (expected.copySourceId) {
    check(create && format === "text" && id.toLowerCase() !== expected.copySourceId.toLowerCase() &&
      id.toLowerCase() !== home.root.id.toLowerCase() && tag && receipt.eTag === tag && typeof receipt.cTag === "string");
  }
  check(!("@odata.deltaLink" in receipt) && (item.root || tag !== item.eTag));
  for (const actor of ["createdBy", "lastModifiedBy"]) {
    if (actor in receipt) check(homeActor(receipt[actor], home.subject));
  }
  const parent = receipt.parentReference;
  if ("sharepointIds" in receipt) {
    const ids = receipt.sharepointIds;
    check(object(ids) && ["tenantId", "siteId", "webId", "listId"].every(key => key in ids));
  }
  if (object(parent)) {
    if ("name" in parent) check(parent.name === home.root.name);
    if ("path" in parent) check(parent.path === "/drives/" + drive + "/root:");
    if (parent.siteId != null) check(parent.driveId === drive && parent.id === home.root.id);
  }

  // A sparse receipt can only select a metadata GET. Require complete
  // independent evidence before fetching content, and again before release.
  async function observe() {
    const data = await metadata(id);
    check(home);
    const saved = homeFile(data, tenant, drive, home);
    check(saved.item.id === id && saved.item.name === name && saved.stamp.kind === format && saved.stamp.size === size &&
      (tag === undefined || tag === saved.item.eTag) && (!("cTag" in receipt) || data.cTag === receipt.cTag) &&
      (item.root || saved.item.eTag !== item.eTag && data.cTag !== expected.cTag));
    if (object(parent) && parent.siteId != null && object(data.parentReference) && data.parentReference.siteId != null) {
      check(parent.siteId === data.parentReference.siteId);
    }
    return saved.stamp;
  }
  const stamp = await observe();
  const actual = await stream(id, stamp);
  check(actual.length === bytes.length && timingSafeEqual(actual, bytes));
  check((await observe()).digest === stamp.digest);
  return { status: "Completed" } as const;
}
