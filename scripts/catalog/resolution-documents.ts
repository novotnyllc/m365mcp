import { createHash } from "node:crypto";
import assert from "node:assert/strict";
import type { ChangeTransport, Resolution, SiblingProof } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const createSource = "v1.0:api/driveitem-put-content.md#PUT /drives/{}/items/{}:/{}:/content";
const updateSource = "v1.0:drives.UpdateItemsContent";
export const documentSources: ReadonlySet<string> = new Set([createSource, updateSource]);
const item = "/drives/{drive-id}/items/{driveItem-id}";
const ids = { "drive-id": "driveId", "driveItem-id": "driveItemId" };
const select = ["id", "name", "size", "file", "folder", "package", "remoteItem", "parentReference", "sharepointIds",
  "eTag", "cTag", "audio", "video", "image", "photo", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle"];
const metadata = [...select, "createdBy", "lastModifiedBy"];
const root = "v1.0:api/driveitem-get.md#GET /me/drive/root";
const mime = new Map([
  ["text", "text/plain"],
  ["xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"],
  ["docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"],
  ["pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"],
]);

// Both upload routes belong to the overwrite family. The conditional guards
// below describe what the client sends. A successful status alone never
// establishes saved bytes or universal provider support for a condition.
export function documentProof(t: ChangeTransport): Action | undefined {
  if (!t.id.startsWith("files.") && t.scope !== "Files.ReadWrite") return;
  const [, format, action] = /^files\.(text|docx|pptx|xlsx)\.(createInRoot|replaceInRoot)$/.exec(t.id) ?? [];
  assert(format && action && t.id === t.authority && t.role === "change" && t.method === "PUT" && t.version === "v1.0" &&
    t.target === "drives" && t.paging === "single" && t.documentation === "driveitem-put-content" &&
    t.effect === "write" && t.scope === "Files.ReadWrite", "unreviewed document change");
  const create = action === "createInRoot";
  const sourceId = create ? createSource : updateSource;
  const accept = mime.get(format);
  const range = format === "text";
  const limit = range ? 8192 : 1_048_576;
  assert(accept && t.path === item + (create ? ":/{name}:/content" : "/content") &&
    t.operationId === (create ? createSource : "drives.UpdateItemsContent"));
  const p = JSON.parse(t.preconditions);
  const workbook = format === "xlsx";
  if (workbook) {
    // Pin the whole literal-cell schema including filename, text restrictions,
    // integer bounds, and 8 rows by 6 columns. No replacement is reviewed.
    assert(create && createHash("sha256").update(JSON.stringify(p.args)).digest("hex") ===
      "969aabe596fd2080a244e50345163ed6c8cadf29f1d82a3e2985554af0f280ed", "unreviewed workbook creation");
  }
  const fields = workbook ? ["name", "rows"] : create ? ["name", "text"] : ["find", "replacement"];
  const from = create ? ["files.drive.root.get"] : ["files.drive.root.children.list", "files.drive.root.byName.get"];
  const required = ["driveId", "driveItemId", ...fields];
  assert(p.args.type === "object" && p.args.additionalProperties === false);
  assert.deepEqual(p.args.required, required);
  assert.deepEqual(Object.keys(p.args.properties).sort(), required.toSorted());
  for (const field of fields) {
    if (workbook && field === "rows") continue;
    const input = p.args.properties[field];
    assert(input.type === "string" && input.allOf?.length === (field === "name" ? 3 : 2));
    if (field === "name") assert(input.allOf[0].pattern.endsWith("\\." + (range ? "txt" : format) + "$"));
    else assert(input.minLength === 1 && input.maxLength === 4000);
  }
  assert.deepEqual(JSON.parse(t.projection), metadata);
  assert.deepEqual(p, {
    args: p.args, ids: create ? { ...ids, name: "name" } : ids, fields, format, limit,
    consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
      driveItemId: { kind: create ? "files.driveRoot" : "files.driveItem", from, parents: ["driveId"] } },
    ...(workbook && { sheet: "Data", origin: "A1", cells: "inline-string-or-integer", formulas: false }),
    guard: create ? "fail" : "etag", condition: create ? "@microsoft.graph.conflictBehavior=fail" : "If-Match",
    homeRoot: true, receiptRevision: "graph:change-receipt:v2", verifySaved: {
      metadata: { method: "GET", version: "v1.0", path: item, operationId: "drives.GetItems",
        documentation: "driveitem-get", scope: "Files.Read", select: metadata },
      content: { method: "GET", version: "beta", path: item + "/contentStream", operationId: "drives.GetItemsContentStream",
        documentation: "driveitem-get-contentstream", scope: "Files.Read", accept, range },
      repeatMetadata: true, exactBytes: true, requireCaller: true },
    contentType: "text/plain", storedMime: accept, status: create ? 201 : 200,
    requiresRights: ["files.drive.root.get", "files.drive.item.get", range ? "files.textRange" : "files.document." + format],
    preflights: t.preflights,
  });
  const [first, second, third] = t.preflights;
  assert(first && first.path === "/me/drive/root" && first.target === "me" && first.version === "v1.0" &&
    first.operationId === root && t.preflights.length === (create ? 1 : 3), "missing home root proof");
  assert.deepEqual(JSON.parse(first.projection), ["root", ...select]);
  assert.deepEqual(JSON.parse(first.preconditions), { ids: {}, select: true, business: true, unshared: true, rootEvidence: true });
  const checks = [{ sourceId: root, scope: "Files.Read", documentation: "driveitem-get" }];
  if (!create) {
    assert(second && third && second.path === item && second.version === "v1.0" && second.operationId === "drives.GetItems" &&
      third.path === item + "/contentStream" && third.version === "beta" && third.operationId === "drives.GetItemsContentStream");
    assert.deepEqual(JSON.parse(second.projection), metadata);
    assert.deepEqual(JSON.parse(second.preconditions), { ids, select: true, business: true, unshared: true,
      folderPath: "parentReference.path", repeatAfterContent: true });
    assert.deepEqual(JSON.parse(third.projection), { format, limit, accept });
    assert.deepEqual(JSON.parse(third.preconditions), { ids, fileEvidence: true, range });
    checks.push({ sourceId: "v1.0:drives.GetItems", scope: "Files.Read", documentation: "driveitem-get" },
      { sourceId: "beta:drives.GetItemsContentStream", scope: "Files.Read", documentation: "driveitem-get-contentstream" });
  }
  return { sourceId, topic: "Files", effect: "overwrite", checks };
}

type NonExcluded = Exclude<Resolution, { kind: "excluded" }>;
export function documentSiblings(first: NonExcluded, seconds: readonly SiblingProof[]) {
  const create = first.sourceId === createSource;
  const workbook = create && seconds.length === 3;
  assert(documentSources.has(first.sourceId) && (seconds.length === 2 || workbook), "incomplete document rights");
  const group = [first, ...seconds];
  assert.deepEqual(group.map(proof => proof.transportId),
    ["text", "docx", "pptx", ...(workbook ? ["xlsx"] : [])].map(format => "files." + format + (create ? ".createInRoot" : ".replaceInRoot")));
  for (const proof of group) {
    const p = JSON.parse(proof.preconditions);
    assert(proof.sourceId === first.sourceId && proof.kind === (create ? "omission" : "selected") &&
      proof.authority === proof.transportId && proof.scope === "Files.ReadWrite" && proof.familyEffect === "overwrite" &&
      proof.version === "v1.0" && proof.target === "drives" && proof.effect === "write" && proof.method === "PUT" &&
      proof.documentation === "driveitem-put-content" && proof.paging === "single" &&
      proof.path === (create ? "/drives/{}/items/{}:/{}:/content" : item + "/content") &&
      p.homeRoot === true && p.format === proof.transportId.split(".")[1] &&
      proof.preflights?.length === (create ? 1 : 3), "unverified document sibling");
  }
}
