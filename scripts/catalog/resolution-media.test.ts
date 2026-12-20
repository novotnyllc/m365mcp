import assert from "node:assert/strict";
import test from "node:test";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { reads } from "../../packages/graph/src/reads/files.ts";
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
});
