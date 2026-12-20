import assert from "node:assert/strict";
import type { Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { verifyWorkbookChain } from "./resolution-workbook.ts";

const item = "/drives/{drive-id}/items/{driveItem-id}";
const photos = new Map([
  ["v1.0:me.GetPhotoContent", "User.Read"],
  ["v1.0:me.contacts.GetPhotoContent", "Contacts.Read"],
  ["v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo/$value", "Contacts.Read"],
]);
export const stream = "beta:drives.GetItemsContentStream";
export const transcript = "v1.0:me.onlineMeetings.GetTranscriptsContent";

export function mediaEvidence(t: Transport, source: Source, registry: ReadonlyMap<string, Transport>,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  const { binary, binaryHelpers, consumes, ids, args } = JSON.parse(t.preconditions);
  if (!binary) {
    assert(binaryHelpers === undefined, "orphan media helper");
    assert(!photos.has(source.id) && source.id !== transcript && source.id !== stream &&
      source.id !== "v1.0:drives.GetItemsContent" && source.id !== "v1.0:me.onenote.GetPagesContent", "missing media contract");
    return;
  }
  assert(t.method === "GET" && t.effect === "read" && t.paging === "single" && t.authority === t.id,
    "unexpected media authority");
  if (binary === "photo") {
    assert(photos.get(source.id) === t.scope && t.documentation === "profilephoto-get" &&
      !binaryHelpers && (source.id === "v1.0:me.GetPhotoContent" || consumes?.contactId), "invalid photo binding");
    assert.deepEqual(JSON.parse(t.projection), { base64: "string", mediaType: "string" });
    return;
  }
  if (binary === "noteText") {
    assert(source.id === "v1.0:me.onenote.GetPagesContent" && t.documentation === "page-get" &&
      t.scope === "Notes.Read" && t.version === "v1.0" && binaryHelpers === undefined, "invalid page text binding");
    assert.deepEqual(ids, { "onenotePage-id": "pageId" });
    assert.deepEqual(args, { pageId: "id" });
    assert.deepEqual(consumes, { pageId: { kind: "onenote.page", from: ["onenote.pages"], global: true } });
    assert.deepEqual(JSON.parse(t.projection), { text: "string" });
    return;
  }
  if (binary === "transcript") {
    assert(source.id === transcript && t.documentation === "calltranscript-get" && t.scope === "OnlineMeetingTranscript.Read.All" &&
      !binaryHelpers && consumes?.meetingId && consumes.transcriptId, "invalid transcript binding");
    assert.deepEqual(consumes.transcriptId.parents, ["meetingId"]);
    assert.deepEqual(JSON.parse(t.projection), { text: "string" });
    return;
  }
  const download = binary === "textDownload";
  const office = ["docx", "xlsx", "pptx"].includes(binary);
  assert((download || binary === "textRange" || office) && t.scope === "Files.Read" &&
    source.id === (download ? "v1.0:drives.GetItemsContent" : stream) &&
    t.documentation === (download ? "driveitem-get-content" : "driveitem-get-contentstream"),
  "unexpected file content source");
  assert.equal(t.authority, office ? "files.document." + binary : "files." + binary, "wrong file format authority");
  assert.deepEqual(args, { driveId: "driveId", driveItemId: "driveItemId",
    ...(!office && { offset: "integer", length: "integer" }) }, "unexpected file arguments");
  assert.deepEqual(ids, { "drive-id": "driveId", "driveItem-id": "driveItemId" });
  assert.deepEqual(JSON.parse(t.projection), office ?
    { format: "string", text: "string", truncated: "boolean", source: "string" } :
    { base64: "string", mediaType: "string", offset: "number", total: "number" });
  const sourceId = "v1.0:drives.GetItems";
  const helper = lookup(sourceId);
  assert(helper?.group.status === "review" && helper.group.effect === "read" && helper.source.kind === "operation" &&
    helper.source.version === "v1.0" && helper.source.method === "GET" && helper.source.path === item &&
    helper.source.operationId === "drives.GetItems" && helper.source.documentation.includes("driveitem-get") &&
    helper.source.scopes.includes("Files.Read") && pages.get("v1.0:api/driveitem-get.md")?.includes("Files.Read"),
  "missing file metadata source");
  assert.deepEqual(binaryHelpers, [{ operationId: "drives.GetItems", version: "v1.0", method: "GET",
    path: item, documentation: "driveitem-get", scope: "Files.Read", consumer: t.operationId, authority: t.id, body: null }]);
  verifyWorkbookChain(t, registry, "fileEvidence");
  return [sourceId];
}
