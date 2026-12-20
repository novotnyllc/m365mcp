import assert from "node:assert/strict";
import test from "node:test";
import { folderAttachmentDetail } from "../../packages/graph/src/reads/mail.ts";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { verifyWorkbookChain } from "./resolution-workbook.ts";
import { driveRootGet, officeReads, reads, rootByName, textRange } from "../../packages/graph/src/reads/files.ts";
import type { Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { mediaEvidence, stream } from "./resolution-media.ts";

const item = "/drives/{drive-id}/items/{driveItem-id}";
const metadata: Source = {
  kind: "operation", version: "v1.0", id: "v1.0:drives.GetItems", operationId: "drives.GetItems",
  topic: "Files", subgroup: "items", method: "GET", path: item, selector: "drives", documentation: ["driveitem-get"],
  scopes: ["Files.Read"], parameters: [], unusual: false, grouped: [], body: false,
};
const source: Source = { ...metadata, version: "beta", id: stream, operationId: "drives.GetItemsContentStream",
  path: item + "/contentStream", documentation: ["driveitem-get-contentstream"] };
const helper = { operationId: "drives.GetItems", version: "v1.0", method: "GET", path: item, documentation: "driveitem-get",
  scope: "Files.Read", consumer: source.operationId, authority: "files.textRange", body: null };
const rules = {
  binary: "textRange", args: { driveId: "driveId", driveItemId: "driveItemId", offset: "integer", length: "integer" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", parents: ["driveId"], from: ["files.drive.root.children.list"] } },
  binaryHelpers: [helper],
};
const transport: Transport = {
  id: helper.authority, authority: helper.authority, method: "GET", effect: "read", path: source.path,
  version: "beta", target: "drives", operationId: helper.consumer, scope: "Files.Read", paging: "single",
  documentation: "driveitem-get-contentstream", preconditions: JSON.stringify(rules),
  projection: JSON.stringify({ base64: "string", mediaType: "string", offset: "number", total: "number" }),
};

test("a bounded content read binds the metadata GET to its own file producer, authority and version", () => {
  const registry = new Map(reads.map(({ transport: t }) => [t.id, t]));
  const verify = (changes: object) => mediaEvidence({ ...transport, preconditions: JSON.stringify({ ...rules, ...changes }) },
    source, registry, id => id === metadata.id ? { source: metadata, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/driveitem-get.md", ["Files.Read"]]]));
  assert.deepEqual(verify({}), [metadata.id]);
  for (const drift of [{ version: "beta" }, { consumer: "other" }, { authority: "files.any" }, { body: {} }]) {
    assert.throws(() => verify({ binaryHelpers: [{ ...helper, ...drift }] }));
  }
  assert.throws(() => verify({ binary: "textDownload" }));
  assert.throws(() => verify({ binaryHelpers: [] }));
  registry.delete("files.drive.root.children.list");
  assert.throws(() => verify({}), /missing workbook producer/);
});

const base = {
  method: "GET", effect: "read", paging: "single", topic: "fixture.list", terms: "fixture", source: "Fixture",
  revision: "1", label: { en: "Read", es: "Leer", ja: "読む" }, description: "Fixture read.",
} as const;

test("saved Office formats bind their own right, read scope and exact file evidence without a workbook session", () => {
  const registry = new Map(reads.map(({ transport: t }) => [t.id, t]));
  for (const binary of ["docx", "pptx", "xlsx"] as const) {
    const t = defineRead({
      ...base, op: "files.document." + binary, binary, target: "drives", version: "beta", scope: "Files.Read",
      path: item + "/contentStream", operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
      fields: { format: "string", source: "string", text: "string", truncated: "boolean" },
      args: { driveId: "driveId", driveItemId: "driveItemId" }, ids: rules.ids, consumes: rules.consumes,
      example: { driveId: "b!file", driveItemId: "item" },
    }).transport;
    const verify = (changes: Partial<Transport>): string[] | undefined => mediaEvidence({ ...t, ...changes }, source, registry,
      () => ({ source: metadata, group: { status: "review", effect: "read" } }),
      new Map([["v1.0:api/driveitem-get.md", ["Files.Read"]]]));
    assert.deepEqual(verify({}), [metadata.id]);
    assert.throws(() => verify({ id: "files.any", authority: "files.any" }));
    assert.throws(() => verify({ scope: "Files.ReadWrite" }));
    assert.throws(() => verify({ preconditions: JSON.stringify({ ...JSON.parse(t.preconditions), args: rules.args }) }));
  }
});

test("page text is restricted to a protected page reference and the bound v1.0 content source", () => {
  const t = defineRead({
    ...base, op: "onenote.text", binary: "noteText", target: "me", version: "v1.0", scope: "Notes.Read",
    documentation: "page-get", operationId: "me.onenote.GetPagesContent", path: "/me/onenote/pages/{onenotePage-id}/content",
    fields: { text: "string" }, args: { pageId: "id" }, ids: { "onenotePage-id": "pageId" }, example: { pageId: "page" },
    consumes: { pageId: { kind: "onenote.page", from: ["onenote.pages"], global: true } },
  }).transport;
  const row = { ...metadata, id: "v1.0:" + t.operationId, path: t.path, operationId: t.operationId };
  const verify = (changes: Partial<Transport>): string[] | undefined => mediaEvidence({ ...t, ...changes }, row, new Map(), () => undefined, new Map());
  verify({});
  assert.throws(() => verify({ version: "beta" }));
  assert.throws(() => verify({ preconditions: t.preconditions.replace("onenote.pages", "other") }));
  const shared = { id: "onenote.sharedText", authority: "onenote.sharedText", scope: "Notes.Read.All",
    preconditions: t.preconditions.replaceAll("onenote.page", "onenote.sharedPage") };
  verify(shared);
  assert.throws(() => verify({ ...shared, scope: "Notes.Read" }));
  assert.throws(() => verify({ ...shared, preconditions: t.preconditions }));
});

test("protected mail attachments require the exact message parent and the independently cited Mail.Read permission", () => {
  const path = "/me/mailFolders/{mailFolder-id}/messages/{message-id}";
  const op = "me.mailFolders.messages.ListAttachments";
  const { transport } = defineRead({
    op: "mail.attachments.inFolder", topic: "mail.attachments", source: "Mail", revision: "1", effect: "read",
    label: { en: "Attachments", es: "Adjuntos", ja: "添付" }, terms: "attachments", description: "List attachments.",
    target: "me", method: "GET", version: "v1.0", paging: "page", scope: "Mail.Read", mailAttachmentParent: true,
    operationId: op, path: path + "/attachments", documentation: "message-list-attachments",
    consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.get"] },
      messageId: { kind: "mail.folderMessage", from: ["mail.folders.messages"], parents: ["folderId"] } },
    produces: { field: "id", kind: "mail.attachment" }, args: { folderId: "id", messageId: "id" },
    ids: { "mailFolder-id": "folderId", "message-id": "messageId" }, example: { folderId: "F", messageId: "M" },
    fields: { id: "id", name: { nullable: "string" }, contentType: { nullable: "string" }, size: "number", isInline: "boolean" },
  });
  const row: Source = { ...metadata, id: "v1.0:" + op, path: transport.path, topic: "Mail", selector: "me",
    operationId: op, documentation: ["message-list-attachments"], scopes: ["Mail.Read"] };
  const parent = { ...row, id: "v1.0:me.mailFolders.GetMessages", path, operationId: "me.mailFolders.GetMessages",
    documentation: ["message-get"] };
  const p = JSON.parse(transport.preconditions);
  const verify = (binding: object, scope = "Mail.Read") => mediaEvidence({ ...transport, preconditions: JSON.stringify(binding) },
    row, new Map(), id => id === parent.id ? { source: parent, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/message-get.md", [scope]]]));
  assert.deepEqual(verify(p), [parent.id]);
  assert.throws(() => verify(p, "Mail.ReadBasic"), /parent/);
  assert.throws(() => verify({}));
  assert.throws(() => verify({ ...p, mailAttachmentHelpers: undefined }), /drift/);
  assert.throws(() => verify({ ...p, mailAttachmentHelpers: [{ ...p.mailAttachmentHelpers[0], select: ["id"] }] }), /drift/);
  assert.throws(() => verify({ ...p, consumes: {} }));
  const detail = folderAttachmentDetail.transport;
  const selected = { ...row, id: "v1.0:" + detail.operationId, operationId: detail.operationId, path: detail.path,
    documentation: ["attachment-get"] };
  const confirm = (t: Transport) => mediaEvidence(t, selected, new Map(),
    id => id === parent.id ? { source: parent, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/message-get.md", ["Mail.Read"]]]));
  assert.deepEqual(confirm(detail), [parent.id]);
  const args = JSON.parse(detail.preconditions);
  for (const patch of [{ projection: JSON.stringify({ ...JSON.parse(detail.projection), contentBytes: "string" }) },
    { preconditions: JSON.stringify({ ...args, consumes: p.consumes }) },
    { preconditions: JSON.stringify({ ...args, mailAttachmentHelpers: p.mailAttachmentHelpers }) },
    { path: detail.path + "/$value" }, { scope: "Mail.ReadBasic" }]) {
    assert.throws(() => confirm({ ...detail, ...patch }));
  }
});

test("saved file reads require an independently bound root and exact single-file producer", () => {
  const all = [...reads, driveRootGet, rootByName];
  const registry = new Map(all.map(({ transport: t }) => [t.id, t]));
  for (const contract of [textRange, ...officeReads]) {
    verifyWorkbookChain(contract.transport, registry, "fileEvidence");
    assert.throws(() => verifyWorkbookChain(contract.transport, registry, "workbookEvidence"));
    for (const read of [driveRootGet, rootByName]) {
      const altered = new Map(registry);
      altered.delete(read.right.id);
      assert.throws(() => verifyWorkbookChain(contract.transport, altered, "fileEvidence"));
      const rules = JSON.parse(read.transport.preconditions);
      delete rules.matchArgs;
      altered.set(read.right.id, { ...read.transport, preconditions: JSON.stringify(rules) });
      assert.throws(() => verifyWorkbookChain(contract.transport, altered, "fileEvidence"));
    }
  }
});
