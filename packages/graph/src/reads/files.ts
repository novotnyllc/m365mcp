import { namedRoot, rootNameSpec } from "../root-name.ts";
import { defineRead } from "../contracts.ts";
import { exampleDriveId as drive } from "../drive-example.ts";

const fromItems = ["files.drive.root.children.list", "files.drive.item.children.list"];
const itemRefs = {
  driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: { kind: "files.driveItem", from: fromItems, parents: ["driveId"] },
};

const savedItemRefs = { ...itemRefs,
  driveItemId: { ...itemRefs.driveItemId, from: [...fromItems, namedRoot] },
};

// Producer of the caller's own personal and business drives. Owner and driveType are checked before projection.
export const listDrives = defineRead({
  op: "files.drives.list", topic: "files.drives", source: "Files",
  label: { en: "List drives", es: "Ver unidades", ja: "ドライブを表示" },
  description: "List your personal and business drives.", terms: "drives files unidades ドライブ", example: {},
  revision: "1", scope: "Files.Read", target: "me", effect: "read",
  version: "v1.0", method: "GET", path: "/me/drives", operationId: "me.ListDrives", documentation: "drive-list",
  paging: "page", ownDrive: true, produces: { field: "id", kind: "files.drive" },
  fields: { id: "driveId", name: "string", driveType: "string" },
});

// Root children of a drive reached through the drive producer. The parent drive is bound by matchArgs and remoteItem is rejected.
export const rootChildren = defineRead({
  op: "files.drive.root.children.list", topic: "files.drive", source: "Files",
  label: { en: "List items in drive root", es: "Ver elementos de la raiz", ja: "ドライブのルートの項目を表示" },
  description: "List items at the root of a drive you can access.",
  terms: "root children files drive raiz archivos ルート 項目",
  example: { driveId: drive },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/root/children",
  operationId: "v1.0:resources/onedrive.md#GET /drives/{}/root/children", documentation: "driveitem-list-children",
  paging: "page", args: { driveId: "driveId" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: itemRefs.driveId },
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" }, workbookEvidence: true, fileEvidence: true,
  produces: { field: "id", kind: "files.driveItem" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// One drive item in a drive reached through the drive producer and a driveItem producer.
export const itemGet = defineRead({
  op: "files.drive.item.get", topic: "files.drive", source: "Files",
  label: { en: "Get drive item", es: "Ver elemento de unidad", ja: "ドライブ項目を表示" },
  description: "Get one item in a drive you can access.",
  terms: "item file folder archivo elemento 項目 ファイル",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "2", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}",
  operationId: "drives.GetItems", documentation: "driveitem-get",
  paging: "single", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: savedItemRefs,
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// Children of one drive item. Parent drive and parent item are bound by matchArgs.
export const itemChildren = defineRead({
  op: "files.drive.item.children.list", topic: "files.drive", source: "Files",
  label: { en: "List items in folder", es: "Ver elementos de carpeta", ja: "フォルダーの項目を表示" },
  description: "List items in a folder you can access.",
  terms: "children folder files carpeta archivos フォルダー 項目",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/children",
  operationId: "drives.items.ListChildren", documentation: "driveitem-list-children",
  paging: "page", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  localItem: true, matchArgs: { "parentReference.driveId": "driveId", "parentReference.id": "driveItemId" }, workbookEvidence: true, fileEvidence: true,
  produces: { field: "id", kind: "files.driveItem" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// Version list of one drive item. Versions carry no parentReference, so the parent item binding is the consumer chain.
export const itemVersions = defineRead({
  op: "files.drive.item.versions.list", topic: "files.drive", source: "Files",
  label: { en: "List item versions", es: "Ver versiones del elemento", ja: "項目のバージョンを表示" },
  description: "List earlier versions of a file you can access.",
  terms: "versions history archivo versiones バージョン",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/versions",
  operationId: "drives.items.ListVersions", documentation: "driveitem-list-versions",
  paging: "page", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  fields: { id: "versionId", size: "number" }, produces: { field: "id", kind: "files.version" },
});


// Bounded text range of a local .txt file through the beta contentStream route. Range is a request header, not a query.
export const textRange = defineRead({
  op: "files.textRange", topic: "files.drive", source: "Files",
  label: { en: "Read text range", es: "Leer rango de texto", ja: "テキストの範囲を読む" },
  description: "Read a bounded byte range of a local .txt file you own.",
  terms: "text read range txt texto archivo", example: { driveId: drive, driveItemId: "01ABCDEF", offset: 1, length: 4 },
  revision: "2", scope: "Files.Read", target: "drives", effect: "read",
  version: "beta", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/contentStream",
  operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
  paging: "single", binary: "textRange",
  args: { driveId: "driveId", driveItemId: "driveItemId", offset: "integer", length: "integer" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: savedItemRefs,
  fields: { base64: "string", mediaType: "string", offset: "number", total: "number" },
});

// Read-only docx text from the saved file through the beta contentStream route, with the format checked by the binary kind.
export const docxDocument = defineRead({
  op: "files.document.docx", topic: "files.document", source: "Files",
  label: { en: "Read Word document", es: "Leer Documento de Word", ja: "Word ドキュメントを読む" },
  description: "Read text from a saved docx file you own. Output is untrusted text.",
  terms: "docx office document documento archivo", example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "2", scope: "Files.Read", target: "drives", effect: "read",
  version: "beta", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/contentStream",
  operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
  paging: "single", binary: "docx",
  args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: savedItemRefs,
  fields: { format: "string", source: "string", text: "string", truncated: "boolean" },
});

// Read-only pptx text from the saved file through the beta contentStream route, with the format checked by the binary kind.
export const pptxDocument = defineRead({
  op: "files.document.pptx", topic: "files.document", source: "Files",
  label: { en: "Read PowerPoint slides", es: "Leer Diapositivas de PowerPoint", ja: "PowerPoint スライドを読む" },
  description: "Read text from a saved pptx file you own. Output is untrusted text.",
  terms: "pptx office document documento archivo", example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "2", scope: "Files.Read", target: "drives", effect: "read",
  version: "beta", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/contentStream",
  operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
  paging: "single", binary: "pptx",
  args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: savedItemRefs,
  fields: { format: "string", source: "string", text: "string", truncated: "boolean" },
});

// Read-only xlsx text from the saved file through the beta contentStream route, with the format checked by the binary kind.
export const xlsxDocument = defineRead({
  op: "files.document.xlsx", topic: "files.document", source: "Files",
  label: { en: "Read saved Excel values", es: "Leer valores guardados de Excel", ja: "保存済み Excel の値を読む" },
  description: "Read text from a saved xlsx file you own. Output is untrusted text.",
  terms: "xlsx office document documento archivo", example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "2", scope: "Files.Read", target: "drives", effect: "read",
  version: "beta", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/contentStream",
  operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
  paging: "single", binary: "xlsx",
  args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: savedItemRefs,
  fields: { format: "string", source: "string", text: "string", truncated: "boolean" },
});

// Same bounded text range through the v1.0 content route, a distinct authority that follows only the documented redirect.
export const textDownload = defineRead({
  op: "files.textDownload", topic: "files.drive", source: "Files",
  label: { en: "Download text range", es: "Descargar rango de texto", ja: "テキストの範囲をダウンロード" },
  description: "Download a bounded byte range of a local .txt file you own.",
  terms: "text download range txt texto archivo", example: { driveId: drive, driveItemId: "01ABCDEF", offset: 1, length: 4 },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/content",
  operationId: "drives.GetItemsContent", documentation: "driveitem-get-content",
  paging: "single", binary: "textDownload",
  args: { driveId: "driveId", driveItemId: "driveItemId", offset: "integer", length: "integer" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  fields: { base64: "string", mediaType: "string", offset: "number", total: "number" },
});


// Bounded search of one drive root under a producer-bound drive. The q text is typed and encoded by the contract.
export const rootSearch = defineRead({
  op: "files.drive.root.search", topic: "files.drive", source: "Files",
  label: { en: "Search drive files", es: "Buscar archivos de la unidad", ja: "ドライブ内のファイルを検索" },
  description: "Search the root of a drive you can access. The response contains metadata only: name, size, file type, or child count. Matches are not guaranteed to be name-only.",
  terms: "search find files drive buscar archivos ファイル 検索", example: { driveId: drive, q: "report" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/root/search(q='{q}')",
  operationId: "v1.0:api/driveitem-search.md#GET /drives/{}/root/search(q='{}')", documentation: "driveitem-search",
  paging: "page", pagingKey: "$skipToken", driveSearch: true,
  args: { driveId: "driveId", q: "text" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] } },
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  fields: { name: "string", size: "number", file: { nullable: { mimeType: "string" } }, folder: { nullable: { childCount: "number" } } },
});
// The protected root is a destination and a parent proof, never a file reference.
export const driveRootGet = defineRead({
  op: "files.drive.root.get", topic: "files.drive", source: "Files",
  label: { en: "Read own drive root", es: "Leer la raíz de mi unidad", ja: "自分のドライブのルートを読む" },
  description: "Read the root of your business drive for document evidence.",
  terms: "root drive raíz ルート", example: { driveId: drive },
  revision: "1", scope: "Files.Read", target: "me", effect: "read",
  version: "v1.0", method: "GET", path: "/me/drive/root",
  operationId: "v1.0:api/driveitem-get.md#GET /me/drive/root", documentation: "driveitem-get",
  paging: "single", rootEvidence: true, localItem: true,
  args: { driveId: "driveId" }, consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] } },
  matchArgs: { "parentReference.driveId": "driveId" },
  produces: { field: "id", kind: "files.driveRoot" },
  fields: { id: "driveItemId" },
});
export const rootByName = defineRead({
  ...rootNameSpec(), source: "Files",
  label: { en: "Find a file by exact name in my OneDrive root", es: "Buscar un archivo por nombre exacto en la raíz de mi OneDrive",
    ja: "自分の OneDrive のルートでファイル名を完全一致で検索" },
  description: "Get a single unshared TXT, DOCX, PPTX or XLSX file reference by exact name in your business OneDrive root.",
  terms: "exact name root file nombre exacto raíz archivo 完全一致 名前 ルート",
  example: { driveId: drive, driveItemId: "01ABCDEF", name: "Notes.docx" },
});

export const reads = Object.freeze([listDrives, rootChildren, itemGet, itemChildren, itemVersions, textRange, textDownload, rootSearch]);

// Build-only evidence: the unverified v1.0 redirect read is in the shared evidence array and is excluded from release selection by the registry.
export const buildOnlyReads = Object.freeze([textDownload]);
// Saved Office text reads have distinct format rights.
export const officeReads = Object.freeze([docxDocument, pptxDocument, xlsxDocument]);
