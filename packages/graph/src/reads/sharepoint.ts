import { siteBranchSpecs } from "../site-term-branches.ts";
import { defineRead, type Arg, type ReadContract } from "../contracts.ts";
import type { Consumes } from "../references.ts";

const base = {
  method: "GET", effect: "read", scope: "Sites.Read.All", revision: "1", version: "v1.0",
  source: "SharePoint", target: "sites", paging: "page",
} as const;

const guid = "11111111-2222-3333-4444-555555555555";
const site = "/sites/{site-id}";
const siteKind = "sharepoint.site";
const entrySites = ["sharepoint.sites.followed", "sharepoint.sites.root"];
const inSite = {
  args: { siteId: "siteId" }, ids: { "site-id": "siteId" },
  consumes: { siteId: { kind: siteKind, from: [...entrySites, "sharepoint.sites.get"] } },
  example: { siteId: "example.sharepoint.com," + guid + ",aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee" },
} as const;

type Parent = {
  args: Readonly<Record<string, Arg>>; ids: Readonly<Record<string, string>>;
  consumes: Consumes; example: Record<string, unknown>;
};

// Every local ID is scoped to the exact producer and all of its path ancestors.
function child(parent: Parent, slot: string, key: string, type: Arg, example: string, producer: string) {
  return {
    args: { ...parent.args, [key]: type }, ids: { ...parent.ids, [slot]: key },
    consumes: { ...parent.consumes, [key]: { kind: producer, from: [producer], parents: Object.keys(parent.args) } },
    example: { ...parent.example, [key]: example },
  };
}

function produces(kind: string) {
  return { field: "id", kind };
}

const text = { optional: { nullable: "string" } } as const;
const flag = { optional: { nullable: "boolean" } } as const;
const dates = { createdDateTime: text, lastModifiedDateTime: text };
const sites = {
  ...base, topic: "sharepoint.sites", tenantSite: true, produces: produces(siteKind),
  fields: { id: "siteId", displayName: text, name: text, lastModifiedDateTime: text },
} as const;
const lists = { ...base, ...inSite, topic: "sharepoint.lists" };
const list = site + "/lists/{list-id}";
const inList = child(inSite, "list-id", "listId", "guid", guid, "sharepoint.lists.list");
const listFields = {
  id: "guid", name: "string", displayName: text, list: { template: "string", contentTypesEnabled: flag }, lastModifiedDateTime: text,
} as const;

const items = { ...base, ...inList, topic: "sharepoint.items" };
const item = list + "/items/{listItem-id}";
const inItem = child(inList, "listItem-id", "itemId", "listItemId", "7", "sharepoint.items.list");
const itemFields = {
  id: "listItemId", ...dates, contentType: { optional: { nullable: { name: text } } },
} as const;
const versions = { ...base, ...inItem, topic: "sharepoint.versions" };
const versionFields = { id: "versionId", lastModifiedDateTime: "string" } as const;
const setFields = { id: "listItemId", createdDateTime: "string", shouldCaptureMinorVersion: flag } as const;

const pages = { ...base, ...inSite, topic: "sharepoint.pages" };
// Cast paths end in a type name, so compare the selected ID via matchArgs and
// omit it from single-page projections instead of returning a raw identifier.
const pageSummary = { title: "string", pageLayout: text, lastModifiedDateTime: text } as const;
const pageFields = { id: "guid", ...pageSummary } as const;
const articleSummary = { ...pageSummary, promotionKind: text, showComments: flag };
const inPage = child(inSite, "page-id", "pageId", "guid", guid, "sharepoint.pages.articles");
const page = site + "/pages/{page-id}/microsoft.graph.sitePage";

const columns = { ...base, topic: "sharepoint.columns" };
const columnFields = { id: "guid", name: "string", displayName: text, required: flag, readOnly: flag } as const;
const columnDetails = {
  ...columnFields, indexed: flag, enforceUniqueValues: flag,
  choice: { optional: { nullable: {
    allowTextEntry: flag, choices: { optional: ["string"] }, displayAs: text,
  } } },
  text: { optional: { nullable: {
    allowMultipleLines: flag, appendChangesToExistingText: flag, maxLength: { optional: { nullable: "number" } },
  } } },
} as const;
// The columnDefinition reference omits term on site and list columns.
// Content type columns can describe tag settings without expanding their term set.
const typeColumnDetails = {
  ...columnDetails, term: { optional: { nullable: { allowMultipleValues: flag, showFullyQualifiedName: flag } } },
} as const;
const types = { ...base, topic: "sharepoint.types" };
const typeFields = { id: "id", name: "string", readOnly: flag, sealed: flag } as const;
const inSiteType = child(inSite, "contentType-id", "typeId", "id", "0x01", "sharepoint.types.site");
const inListType = child(inList, "contentType-id", "typeId", "id", "0x01", "sharepoint.types.list");
const siteType = site + "/contentTypes/{contentType-id}";
const listType = list + "/contentTypes/{contentType-id}";

const layout = page + "/canvasLayout";
const section = layout + "/horizontalSections/{section-id}";
const inSection = child(inPage, "section-id", "sectionId", "id", "1", "sharepoint.pages.sections");
const inColumn = child(inSection, "column-id", "columnId", "id", "1", "sharepoint.pages.columns");
const sectionFields = { id: "id", layout: "string", emphasis: text } as const;
const width = { id: "id", width: "number" } as const;
// A text web part has no standard data. Keep its place in page order without
// exposing HTML, audience settings, links, properties or processed content.
const partFields = { id: "guid", data: { optional: { nullable: { title: text, dataVersion: text } } } } as const;
const parts = { ...pages, ...inPage, documentation: "webpart-list", fields: partFields,
  skipSelect: true, skipTop: true } as const;
const inPart = child(inPage, "webpart-id", "partId", "guid", guid, "sharepoint.pages.parts");
const part = page + "/webParts/{webpart-id}";
const coordinate = { optional: { nullable: "number" } } as const;
const progress = {
  status: "string", type: text, percentageComplete: { optional: { nullable: "number" } },
  createdDateTime: text, lastActionDateTime: text,
} as const;
const taxonomy = { ...base, ...inSite, topic: "sharepoint.taxonomy", scope: "TermStore.Read.All" };
const store = site + "/termStore";
const group = store + "/groups/{group-id}";
const inGroup = child(inSite, "group-id", "groupId", "guid", guid, "sharepoint.taxonomy.groups");
const groupFields = { id: "guid", displayName: "string", scope: text } as const;
const localizedNames = [{ languageTag: "string", name: "string" }] as const;

const set = store + "/sets/{set-id}";
const term = set + "/terms/{term-id}";
const inSetGroup = child(inGroup, "set-id", "setId", "guid", guid, "sharepoint.taxonomy.sets");
const inSet = child(inSite, "set-id", "setId", "guid", guid, "sharepoint.taxonomy.set");
const inTerm = child(inSet, "term-id", "termId", "guid", guid, "sharepoint.taxonomy.terms");
const termSummary = {
  labels: [{ name: "string", languageTag: "string", isDefault: "boolean" }], lastModifiedDateTime: text,
} as const;

export const reads: readonly ReadContract[] = [
  defineRead({
    ...sites, op: "sharepoint.sites.followed", target: "me", path: "/me/followedSites",
    operationId: "me.ListFollowedSites", documentation: "sites-list-followed", example: { limit: 5 },
    label: { en: "List followed sites", es: "Ver sitios seguidos", ja: "フォロー中のサイト一覧" },
    description: "Read the names and modification dates of sites you follow in your organization.",
    terms: "followed sites following sitios seguidos フォロー サイト",
  }),
  defineRead({
    ...sites, op: "sharepoint.sites.search", path: "/sites", siteSearch: true,
    operationId: "sites.site.ListSite", documentation: "site-search",
    args: { query: "text" }, example: { query: "Project updates", limit: 5 },
    label: { en: "Search for SharePoint sites", es: "Buscar sitios de SharePoint", ja: "SharePoint サイトを検索" },
    description: "Find sites by keyword in your organization. Check a result before opening its lists or pages.",
    terms: "search sites keywords buscar sitios palabras clave サイト 検索 キーワード",
  }),
  defineRead({
    ...sites, op: "sharepoint.sites.root", paging: "single", path: "/sites/root",
    operationId: "v1.0:api/site-get.md#GET /sites/root", documentation: "site-get", example: {},
    label: { en: "Find the root site", es: "Ver el sitio raíz", ja: "ルートサイトを確認" },
    description: "Read your organization’s root site name and last modification date.",
    terms: "root site home sitio raíz inicio ルート サイト",
  }),
  defineRead({
    ...sites, ...inSite, op: "sharepoint.sites.get", paging: "single", path: site,
    operationId: "sites.site.GetSite", documentation: "site-get",
    // A complete site ID includes host, collection and web. Revalidate a search result or subsite
    // as a standalone site before any reads that bind another resource beneath it.
    consumes: { siteId: { kind: siteKind, from: [...entrySites, "sharepoint.sites.children", "sharepoint.sites.search"], global: true } },
    fields: { ...sites.fields, createdDateTime: text, isPersonalSite: flag },
    label: { en: "Check a SharePoint site", es: "Consultar un sitio de SharePoint", ja: "SharePoint サイトの確認" },
    description: "Check a search result, followed site, root site or subsite and read its name, dates and personal site flag.",
    terms: "site details verify sitio detalles verificar サイト 詳細 確認",
  }),
  defineRead({
    ...sites, ...inSite, op: "sharepoint.sites.children", path: site + "/sites",
    operationId: "sites.ListSites", documentation: "site-list-subsites",
    label: { en: "List subsites", es: "Ver subsitios", ja: "サブサイト一覧" },
    description: "Read names and modification dates of immediate subsites under the selected site.",
    terms: "subsites child sites subsitios sitios secundarios サブサイト 子サイト",
  }),
  defineRead({
    ...base, ...inSite, topic: "sharepoint.sites", op: "sharepoint.sites.locale", version: "beta", paging: "single",
    path: site + "/settings", operationId: "beta:api/sitesettings-get.md#GET /sites/{}/settings",
    documentation: "sitesettings-get", fields: { languageTag: "string", timeZone: "string" },
    label: { en: "Check site language and time zone", es: "Consultar idioma y zona horaria del sitio", ja: "サイトの言語とタイムゾーン" },
    description: "Read the selected site’s language tag and time zone.",
    terms: "site settings language time zone configuración idioma zona horaria サイト設定 言語 タイムゾーン",
  }),
  defineRead({
    ...lists, op: "sharepoint.lists.list", path: site + "/lists", operationId: "sites.ListLists",
    documentation: "list-list", fields: listFields, produces: produces("sharepoint.lists.list"),
    label: { en: "List SharePoint lists and libraries", es: "Ver listas y bibliotecas", ja: "リストとライブラリの一覧" },
    description: "Find lists and document libraries by name, template and modification date in the selected site.",
    terms: "lists document libraries template listas bibliotecas documentos リスト ドキュメント ライブラリ",
  }),
  defineRead({
    ...lists, ...inList, op: "sharepoint.lists.get", path: list, paging: "single", operationId: "sites.GetLists",
    documentation: "list-get", fields: { ...listFields, createdDateTime: text },
    label: { en: "Check a list or library", es: "Consultar una lista o biblioteca", ja: "リストまたはライブラリの確認" },
    description: "Check one list’s name, template, content type support and dates without reading items.",
    terms: "list library settings template lista biblioteca plantilla リスト ライブラリ 設定",
  }),
  defineRead({
    ...items, op: "sharepoint.items.list", path: list + "/items", operationId: "sites.lists.ListItems",
    documentation: "listitem-list", fields: itemFields, produces: produces("sharepoint.items.list"),
    // The listItem collection reference only promises filter and expand. Read
    // the bounded default page and never expand field values or file contents.
    skipSelect: true, skipTop: true,
    label: { en: "List item metadata", es: "Ver metadatos de elementos", ja: "リスト項目のメタデータ一覧" },
    description: "Read item dates and content type names from one list, without custom field values.",
    terms: "list items dates content type elementos fechas tipo de contenido リスト 項目 日付 コンテンツタイプ",
  }),
  defineRead({
    ...items, ...inItem, op: "sharepoint.items.get", path: item, paging: "single",
    operationId: "sites.lists.GetItems", documentation: "listitem-get", fields: itemFields,
    label: { en: "Check one list item", es: "Consultar un elemento de lista", ja: "リスト項目の確認" },
    description: "Check the dates and content type name of one item from the selected list.",
    terms: "item metadata content type elemento metadatos tipo de contenido 項目 メタデータ コンテンツタイプ",
  }),
  defineRead({
    ...items, ...inItem, op: "sharepoint.items.title", path: item, paging: "single", listTitle: true,
    operationId: "sites.lists.GetItems", documentation: "listitem-get",
    fields: { id: "listItemId", fields: { Title: { nullable: "string" } } },
    label: { en: "Read a list item title", es: "Leer el título de un elemento", ja: "リスト項目のタイトルを確認" },
    description: "Read the Title field of one selected list item without other field values or attachments.",
    terms: "item title field título campo elemento 項目 タイトル フィールド",
  }),
  defineRead({
    ...versions, op: "sharepoint.versions.list", path: item + "/versions", operationId: "sites.lists.items.ListVersions",
    documentation: "listitem-list-versions", fields: versionFields, produces: produces("sharepoint.versions.list"),
    label: { en: "List versions of a SharePoint list item", es: "Ver versiones de un elemento de lista de SharePoint", ja: "SharePoint リスト項目のバージョン履歴" },
    description: "Read modification dates for versions of one list item without past field values.",
    terms: "item version history historial versiones elemento 項目 バージョン 履歴",
  }),
  defineRead({
    ...versions, ...child(inItem, "listItemVersion-id", "versionId", "versionId", "1.0", "sharepoint.versions.list"),
    op: "sharepoint.versions.get", path: item + "/versions/{listItemVersion-id}", paging: "single",
    operationId: "sites.lists.items.GetVersions", documentation: "listitemversion-get", fields: versionFields,
    label: { en: "Check an item version", es: "Consultar una versión del elemento", ja: "項目のバージョンを確認" },
    description: "Check when a selected version of one item was last modified.",
    terms: "item version modified versión elemento modificación 項目 バージョン 更新",
  }),
  defineRead({
    ...versions, op: "sharepoint.versions.sets", path: item + "/documentSetVersions",
    operationId: "sites.lists.items.ListDocumentSetVersions", documentation: "listitem-list-documentsetversions",
    fields: setFields, produces: produces("sharepoint.versions.sets"),
    label: { en: "List document set versions", es: "Ver versiones del conjunto de documentos", ja: "ドキュメントセットの履歴" },
    description: "Read document set capture times and whether minor versions were included.",
    terms: "document set versions conjunto documentos versiones ドキュメントセット バージョン",
  }),
  defineRead({
    ...versions, ...child(inItem, "documentSetVersion-id", "setVersionId", "listItemId", "2", "sharepoint.versions.sets"),
    op: "sharepoint.versions.set", path: item + "/documentSetVersions/{documentSetVersion-id}", paging: "single",
    operationId: "sites.lists.items.GetDocumentSetVersions", documentation: "documentsetversion-get",
    fields: { ...setFields, lastModifiedDateTime: text },
    label: { en: "Check a document set version", es: "Consultar una versión del conjunto", ja: "ドキュメントセットのバージョンを確認" },
    description: "Check the dates and minor version flag of a document set snapshot without member files or comments.",
    terms: "document set snapshot captura conjunto documentos ドキュメントセット スナップショット",
  }),
  defineRead({
    ...pages, op: "sharepoint.pages.list", path: site + "/pages", operationId: "sites.ListPages",
    documentation: "basesitepage-list", fields: pageFields, produces: produces("sharepoint.pages.list"),
    label: { en: "List SharePoint pages", es: "Ver páginas de SharePoint", ja: "SharePoint ページ一覧" },
    description: "Read page titles, layouts and modification times on the selected site.",
    terms: "site pages titles páginas sitio títulos サイト ページ タイトル",
  }),
  defineRead({
    ...pages, ...child(inSite, "baseSitePage-id", "pageId", "guid", guid, "sharepoint.pages.list"),
    op: "sharepoint.pages.get", path: site + "/pages/{baseSitePage-id}", paging: "single",
    operationId: "sites.GetPages", documentation: "basesitepage-get", fields: { ...pageFields, createdDateTime: text },
    label: { en: "Check a SharePoint page", es: "Consultar una página de SharePoint", ja: "SharePoint ページの確認" },
    description: "Check the title, layout and dates of one page without reading its contents.",
    terms: "page layout dates diseño página fechas ページ レイアウト 日付",
  }),
  defineRead({
    ...pages, op: "sharepoint.pages.articles", path: site + "/pages/microsoft.graph.sitePage",
    operationId: "v1.0:api/sitepage-list.md#GET /sites/{}/pages/microsoft.graph.sitePage", documentation: "sitepage-list",
    fields: { id: "guid", ...articleSummary }, produces: produces("sharepoint.pages.articles"),
    label: { en: "List site pages and news posts", es: "Ver páginas y noticias del sitio", ja: "サイトページとニュース投稿の一覧" },
    description: "Find site pages by title, layout, promotion and comment settings without reading articles.",
    terms: "site page news article páginas noticias artículos サイトページ ニュース 記事",
  }),
  defineRead({
    ...pages, ...inPage, op: "sharepoint.pages.article", path: page, paging: "single",
    operationId: "v1.0:api/sitepage-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage", documentation: "sitepage-get",
    matchArgs: { id: "pageId" }, fields: { ...articleSummary, showRecommendedPages: flag },
    label: { en: "Check site page settings", es: "Consultar opciones de página del sitio", ja: "サイトページの設定を確認" },
    description: "Check one site page’s title, layout, promotion, comment and recommendation settings.",
    terms: "site page comments recommendations página comentarios recomendaciones サイトページ コメント おすすめ",
  }),
  defineRead({
    ...pages, version: "beta", op: "sharepoint.pages.newsLinks", path: site + "/pages/microsoft.graph.newsLinkPage",
    operationId: "beta:api/newslinkpage-list.md#GET /sites/{}/pages/microsoft.graph.newsLinkPage", documentation: "newslinkpage-list",
    fields: pageFields, produces: produces("sharepoint.pages.newsLinks"),
    label: { en: "List news link titles", es: "Ver títulos de enlaces de noticias", ja: "ニュースリンクのタイトル一覧" },
    description: "Read titles, layouts and dates of news links on one site without returning destinations.",
    terms: "news links headlines titulares enlaces noticias ニュース リンク 見出し",
  }),
  defineRead({
    ...pages, ...child(inSite, "page-id", "pageId", "guid", guid, "sharepoint.pages.newsLinks"),
    version: "beta", op: "sharepoint.pages.newsLink", path: site + "/pages/{page-id}/microsoft.graph.newsLinkPage",
    operationId: "beta:api/newslinkpage-get.md#GET /sites/{}/pages/{}/microsoft.graph.newsLinkPage", documentation: "newslinkpage-get",
    paging: "single", matchArgs: { id: "pageId" }, fields: { ...pageSummary, createdDateTime: text },
    label: { en: "Check a news link title", es: "Consultar el título de un enlace de noticias", ja: "ニュースリンクのタイトルを確認" },
    description: "Check the title, layout and dates of one news link without opening or returning the URL.",
    terms: "news link title dates enlace noticia título fechas ニュース リンク タイトル 日付",
  }),
  defineRead({
    ...pages, version: "beta", op: "sharepoint.pages.templates", path: site + "/pageTemplates/microsoft.graph.pageTemplate",
    operationId: "beta:api/pagetemplate-list.md#GET /sites/{}/pageTemplates/microsoft.graph.pageTemplate", documentation: "pagetemplate-list",
    fields: pageFields, produces: produces("sharepoint.pages.templates"),
    label: { en: "List page templates", es: "Ver plantillas de página", ja: "ページテンプレート一覧" },
    description: "Read template titles, layouts and modification dates on one site.",
    terms: "page templates layouts plantillas páginas diseños ページ テンプレート レイアウト",
  }),
  defineRead({
    ...pages, ...child(inSite, "template-id", "templateId", "guid", guid, "sharepoint.pages.templates"),
    version: "beta", op: "sharepoint.pages.template", path: site + "/pageTemplates/{template-id}/microsoft.graph.pageTemplate",
    operationId: "beta:api/pagetemplate-get.md#GET /sites/{}/pageTemplates/{}/microsoft.graph.pageTemplate", documentation: "pagetemplate-get",
    paging: "single", matchArgs: { id: "templateId" }, fields: { ...pageSummary, createdDateTime: text },
    label: { en: "Check a page template", es: "Consultar una plantilla de página", ja: "ページテンプレートを確認" },
    description: "Check one template’s title, layout and dates without reading its canvas or web parts.",
    terms: "page template dates plantilla página fechas ページ テンプレート 日付",
  }),
  defineRead({
    ...columns, ...inSite, op: "sharepoint.columns.site", path: site + "/columns",
    operationId: "sites.ListColumns", documentation: "site-list-columns", fields: columnFields,
    produces: produces("sharepoint.columns.site"),
    label: { en: "List site columns", es: "Ver columnas del sitio", ja: "サイト列の一覧" },
    description: "Read site column names, labels and required or read-only flags.",
    terms: "site columns fields columnas campos sitio サイト列 フィールド",
  }),
  defineRead({
    ...columns, ...child(inSite, "columnDefinition-id", "columnId", "guid", guid, "sharepoint.columns.site"),
    op: "sharepoint.columns.siteColumn", path: site + "/columns/{columnDefinition-id}", paging: "single",
    operationId: "sites.GetColumns", documentation: "columndefinition-get", revision: "2", fields: columnDetails,
    label: { en: "Check a site column", es: "Consultar una columna del sitio", ja: "サイト列を確認" },
    description: "Check a site column’s configured choices, text limits, indexing and uniqueness.",
    terms: "site column index choices text columna sitio opciones texto サイト列 インデックス 選択肢 テキスト",
  }),
  defineRead({
    ...columns, ...inList, op: "sharepoint.columns.list", path: list + "/columns",
    operationId: "sites.lists.ListColumns", documentation: "list-list-columns", fields: columnFields,
    produces: produces("sharepoint.columns.list"),
    label: { en: "List field definitions", es: "Ver definiciones de campos", ja: "リストのフィールド定義一覧" },
    description: "Read the selected list’s field names, labels and requirements without field values.",
    terms: "list fields columns schema campos columnas lista esquema リスト フィールド 列 定義",
  }),
  defineRead({
    ...columns, ...child(inList, "columnDefinition-id", "columnId", "guid", guid, "sharepoint.columns.list"),
    op: "sharepoint.columns.listColumn", path: list + "/columns/{columnDefinition-id}", paging: "single",
    operationId: "sites.lists.GetColumns", documentation: "columndefinition-get", revision: "2", fields: columnDetails,
    label: { en: "Check a list field", es: "Consultar un campo de lista", ja: "リストのフィールドを確認" },
    description: "Check a list field’s configured choices, text limits and indexing without reading item values or defaults.",
    terms: "list field column index choices text campo lista índice opciones texto リスト 列 フィールド 選択肢 テキスト",
  }),
  defineRead({
    ...types, ...inSite, op: "sharepoint.types.site", path: site + "/contentTypes",
    operationId: "sites.ListContentTypes", documentation: "site-list-contenttypes", fields: typeFields,
    produces: produces("sharepoint.types.site"),
    label: { en: "List site content types", es: "Ver tipos de contenido del sitio", ja: "サイトのコンテンツタイプ一覧" },
    description: "Read content type names and modification restrictions on one site.",
    terms: "site content types tipos contenido sitio サイト コンテンツタイプ",
  }),
  defineRead({
    ...types, ...inSiteType, op: "sharepoint.types.siteType", path: siteType, paging: "single",
    operationId: "sites.GetContentTypes", documentation: "contenttype-get", fields: typeFields,
    label: { en: "Check a site content type", es: "Consultar un tipo de contenido del sitio", ja: "サイトのコンテンツタイプを確認" },
    description: "Check one site content type’s name and read-only or sealed flags.",
    terms: "site type restrictions tipo sitio restricciones サイト タイプ 制限",
  }),
  defineRead({
    ...types, ...inList, op: "sharepoint.types.list", path: list + "/contentTypes",
    operationId: "sites.lists.ListContentTypes", documentation: "list-list-contenttypes", fields: typeFields,
    produces: produces("sharepoint.types.list"),
    label: { en: "List content types for a list", es: "Ver tipos de contenido de la lista", ja: "リストのコンテンツタイプ一覧" },
    description: "Read content type names and modification restrictions in one list.",
    terms: "list content types tipos contenido lista リスト コンテンツタイプ",
  }),
  defineRead({
    ...types, ...inListType, op: "sharepoint.types.listType", path: listType, paging: "single",
    operationId: "sites.lists.GetContentTypes", documentation: "contenttype-get", fields: typeFields,
    label: { en: "Check a list content type", es: "Consultar un tipo de contenido de lista", ja: "リストのコンテンツタイプを確認" },
    description: "Check one list content type’s name and read-only or sealed flags.",
    terms: "list type restrictions tipo lista restricciones リスト タイプ 制限",
  }),
  defineRead({
    ...columns, ...inSiteType, op: "sharepoint.columns.siteType", path: siteType + "/columns",
    operationId: "sites.contentTypes.ListColumns", documentation: "contenttype-list-columns",
    fields: columnFields, produces: produces("sharepoint.columns.siteType"),
    label: { en: "List site content type fields", es: "Ver campos del tipo de sitio", ja: "サイトのコンテンツタイプ列一覧" },
    description: "Read field names and requirements for one site content type.",
    terms: "site type columns campos tipo sitio サイト コンテンツタイプ 列",
  }),
  defineRead({
    ...columns, ...child(inSiteType, "columnDefinition-id", "columnId", "guid", guid, "sharepoint.columns.siteType"),
    op: "sharepoint.columns.siteTypeColumn", path: siteType + "/columns/{columnDefinition-id}", paging: "single",
    operationId: "sites.contentTypes.GetColumns", documentation: "columndefinition-get", revision: "2", fields: typeColumnDetails,
    label: { en: "Check a site content type field", es: "Consultar un campo del tipo de sitio", ja: "サイトのコンテンツタイプ列を確認" },
    description: "Check choices, text limits and tag settings on a site content type field, including whether multiple terms are allowed.",
    terms: "site type field choices tags multiple terms campo tipo sitio opciones etiquetas términos サイト タイプ 列 選択肢 タグ 複数用語",
  }),
  defineRead({
    ...columns, ...inListType, op: "sharepoint.columns.listType", path: listType + "/columns",
    operationId: "sites.lists.contentTypes.ListColumns", documentation: "contenttype-list-columns",
    fields: columnFields, produces: produces("sharepoint.columns.listType"),
    label: { en: "List fields for a list content type", es: "Ver campos del tipo de lista", ja: "リストのコンテンツタイプ列一覧" },
    description: "Read field names and requirements for one list content type.",
    terms: "list type columns campos tipo lista リスト コンテンツタイプ 列",
  }),
  defineRead({
    ...columns, ...child(inListType, "columnDefinition-id", "columnId", "guid", guid, "sharepoint.columns.listType"),
    op: "sharepoint.columns.listTypeColumn", path: listType + "/columns/{columnDefinition-id}", paging: "single",
    operationId: "sites.lists.contentTypes.GetColumns", documentation: "columndefinition-get", revision: "2", fields: typeColumnDetails,
    label: { en: "Check a list content type field", es: "Consultar un campo del tipo de lista", ja: "リストのコンテンツタイプ列を確認" },
    description: "Check a list content type field’s choices, text limits and tag settings without opening its term set.",
    terms: "list type field choices tags multiple terms campo tipo lista opciones etiquetas términos リスト タイプ 列 選択肢 タグ 複数用語",
  }),
  defineRead({
    ...pages, ...inPage, op: "sharepoint.pages.sections", path: layout + "/horizontalSections",
    operationId: "v1.0:api/horizontalsection-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections",
    documentation: "horizontalsection-list", fields: sectionFields, produces: produces("sharepoint.pages.sections"),
    label: { en: "List page sections", es: "Ver secciones de página", ja: "ページのセクション一覧" },
    description: "Read horizontal layouts and emphasis settings on a selected site page without web parts.",
    terms: "page sections layout secciones página diseño ページ セクション レイアウト",
  }),
  defineRead({
    ...pages, ...inSection, op: "sharepoint.pages.section", path: section, paging: "single",
    operationId: "v1.0:api/horizontalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}",
    documentation: "horizontalsection-get", fields: sectionFields,
    label: { en: "Check a page section", es: "Consultar una sección de página", ja: "ページのセクションを確認" },
    description: "Check one horizontal section’s layout and emphasis without expanding its columns.",
    terms: "section emphasis layout sección énfasis diseño セクション 強調 レイアウト",
  }),
  defineRead({
    ...pages, ...inSection, op: "sharepoint.pages.columns", path: section + "/columns",
    operationId: "v1.0:api/horizontalsectioncolumn-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns",
    documentation: "horizontalsectioncolumn-list", fields: width, produces: produces("sharepoint.pages.columns"),
    label: { en: "List section column widths", es: "Ver anchos de columnas de sección", ja: "セクションの列幅一覧" },
    description: "Read column widths in one horizontal page section without web part contents.",
    terms: "page section columns widths columnas anchos sección página ページ セクション 列幅",
  }),
  defineRead({
    ...pages, ...inColumn,
    op: "sharepoint.pages.column", path: section + "/columns/{column-id}", paging: "single",
    operationId: "v1.0:api/horizontalsectioncolumn-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}",
    documentation: "horizontalsectioncolumn-get", fields: width,
    label: { en: "Check a section column width", es: "Consultar el ancho de una columna", ja: "セクションの列幅を確認" },
    description: "Check the width of one column in the selected page section.",
    terms: "page column width ancho columna página ページ 列幅",
  }),
  defineRead({
    ...pages, ...inPage, op: "sharepoint.pages.verticalSection", path: layout + "/verticalSection", paging: "single",
    operationId: "v1.0:api/verticalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection",
    documentation: "verticalsection-get", fields: { emphasis: "string" },
    label: { en: "Check a page side section", es: "Consultar la sección vertical", ja: "ページの垂直セクションを確認" },
    description: "Check the emphasis setting of the selected page’s vertical section.",
    terms: "vertical section emphasis sección vertical énfasis 垂直 セクション 強調",
  }),
  defineRead({
    ...parts, op: "sharepoint.pages.parts", path: page + "/webparts",
    operationId: "v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webparts",
    produces: produces("sharepoint.pages.parts"),
    label: { en: "List page web parts", es: "Ver elementos web de la página", ja: "ページの Web パーツ一覧" },
    description: "Read web parts in page order, with titles and data versions where available. Page text and settings are omitted.",
    terms: "page web parts order title elementos web orden título ページ Web パーツ 順序 タイトル",
  }),
  defineRead({
    ...parts, op: "sharepoint.pages.verticalParts", path: layout + "/verticalSection/webparts",
    operationId: "v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection/webparts",
    produces: produces("sharepoint.pages.verticalParts"),
    label: { en: "List web parts in a page sidebar", es: "Ver elementos web de la sección vertical", ja: "垂直セクションの Web パーツ一覧" },
    description: "Read the order and available titles of web parts in the selected page’s vertical section.",
    terms: "vertical section web parts sidebar sección vertical elementos web 垂直 セクション Web パーツ",
  }),
  defineRead({
    ...parts, ...inColumn, op: "sharepoint.pages.columnParts", path: section + "/columns/{column-id}/webparts",
    operationId: "v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}/webparts",
    produces: produces("sharepoint.pages.columnParts"),
    label: { en: "List web parts in a page column", es: "Ver elementos web de una columna", ja: "ページ列の Web パーツ一覧" },
    description: "Read the order and available titles of web parts in one column of the selected page section.",
    terms: "column web parts section columna elementos web sección 列 Web パーツ セクション",
  }),
  defineRead({
    ...pages, ...inPart, op: "sharepoint.pages.part", path: part,
    operationId: "v1.0:api/webpart-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}",
    documentation: "webpart-get", paging: "single", fields: partFields, skipSelect: true,
    label: { en: "Check a page web part", es: "Consultar un elemento web de página", ja: "ページの Web パーツを確認" },
    description: "Check one web part’s title and data version where available, without its contents or settings.",
    terms: "web part title version elemento web título versión Web パーツ タイトル バージョン",
  }),
  defineRead({
    ...pages, ...inPart, op: "sharepoint.pages.position", path: part + "/getPositionOfWebPart",
    operationId: "v1.0:api/webpart-getposition.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}/getPositionOfWebPart",
    documentation: "webpart-getposition", paging: "single", skipSelect: true,
    fields: { isInVerticalSection: "boolean", horizontalSectionId: coordinate, columnId: coordinate },
    label: { en: "Locate a web part on a page", es: "Localizar un elemento web en la página", ja: "ページの Web パーツの位置を確認" },
    description: "Check whether a selected web part is in the sidebar and read its section and column numbers when available.",
    terms: "web part position section column ubicación elemento web sección columna Web パーツ 位置 セクション 列",
  }),
  defineRead({
    ...base, ...inSite, topic: "sharepoint.sites", op: "sharepoint.sites.progress", path: site + "/operations",
    operationId: "sites.ListOperations", documentation: "site-list-operations", fields: progress,
    label: { en: "Check site operation progress", es: "Ver progreso de operaciones del sitio", ja: "サイト操作の進捗を確認" },
    description: "Read the status, progress and times of background operations on this site.",
    terms: "site operation status progress estado progreso operaciones sitio サイト 操作 進捗",
  }),
  defineRead({
    ...lists, ...inList, op: "sharepoint.lists.progress", path: list + "/operations",
    operationId: "sites.lists.ListOperations", documentation: "list-list-operations", fields: progress,
    label: { en: "Check list operation progress", es: "Ver progreso de operaciones de la lista", ja: "リスト操作の進捗を確認" },
    description: "Read the status, progress and times of background operations in the selected list.",
    terms: "list operation progress status lista progreso operaciones estado リスト 操作 進捗",
  }),
  defineRead({
    ...taxonomy, op: "sharepoint.taxonomy.languages", path: store, paging: "single",
    operationId: "sites.GetTermStore", documentation: "termstore-store-get",
    fields: { defaultLanguageTag: "string", languageTags: ["string"] },
    label: { en: "Check site term languages", es: "Consultar idiomas de términos del sitio", ja: "サイトの用語の言語を確認" },
    description: "Read the default and available languages in this site’s term store.",
    terms: "taxonomy term store languages taxonomía almacén términos idiomas 分類 用語ストア 言語",
  }),
  defineRead({
    ...taxonomy, op: "sharepoint.taxonomy.groups", path: store + "/groups",
    operationId: "sites.termStore.ListGroups", documentation: "termstore-list-groups",
    fields: groupFields, produces: produces("sharepoint.taxonomy.groups"),
    label: { en: "List site term groups", es: "Ver grupos de términos del sitio", ja: "サイトの用語グループ一覧" },
    description: "Read term group names and scopes available through the selected site.",
    terms: "taxonomy term groups taxonomía grupos términos 分類 用語グループ",
  }),
  defineRead({
    ...taxonomy, ...inGroup, op: "sharepoint.taxonomy.group", path: group, paging: "single",
    operationId: "sites.termStore.GetGroups", documentation: "termstore-group-get",
    fields: { ...groupFields, createdDateTime: text },
    label: { en: "Check a site term group", es: "Consultar un grupo de términos", ja: "サイトの用語グループを確認" },
    description: "Check the name, scope and creation time of one term group in the selected site.",
    terms: "taxonomy group scope taxonomía grupo ámbito 分類 グループ 範囲",
  }),
  defineRead({
    ...taxonomy, ...inGroup, op: "sharepoint.taxonomy.sets", path: group + "/sets",
    operationId: "sites.termStore.groups.ListSets", documentation: "termstore-group-list-sets",
    fields: { id: "guid", localizedNames }, produces: produces("sharepoint.taxonomy.sets"),
    label: { en: "List term sets in a group", es: "Ver conjuntos de términos del grupo", ja: "グループの用語セット一覧" },
    description: "Read localized term set names in the selected site’s term group.",
    terms: "term sets taxonomy language conjuntos términos taxonomía idioma 用語セット 分類 言語",
  }),
  defineRead({
    ...taxonomy, ...inSetGroup, op: "sharepoint.taxonomy.set", path: set, paging: "single",
    operationId: "sites.termStore.GetSets", documentation: "termstore-set-get",
    termSet: true, ids: { ...inSite.ids, "set-id": "setId" }, matchArgs: { "parentGroup.id": "groupId" },
    fields: { id: "guid", localizedNames, createdDateTime: text }, produces: produces("sharepoint.taxonomy.set"),
    label: { en: "Check a site term set", es: "Consultar un conjunto de términos", ja: "サイトの用語セットを確認" },
    description: "Check localized names and creation time of a term set under its original group and site.",
    terms: "term set names localized conjunto términos nombres idiomas 用語セット 名前 言語",
  }),
  defineRead({
    ...taxonomy, ...inSet, op: "sharepoint.taxonomy.terms", path: set + "/children",
    operationId: "sites.termStore.sets.ListChildren", documentation: "termstore-term-list-children",
    fields: { id: "guid", ...termSummary }, produces: produces("sharepoint.taxonomy.terms"),
    label: { en: "List top-level terms", es: "Ver términos de primer nivel", ja: "最上位の用語一覧" },
    description: "Read top-level labels, language tags and default names in the verified term set.",
    terms: "taxonomy root terms labels etiquetas términos raíz 分類 用語 ラベル",
  }),
  defineRead({
    ...taxonomy, ...inTerm, op: "sharepoint.taxonomy.term", path: term, paging: "single",
    operationId: "sites.termStore.sets.GetTerms", documentation: "termstore-term-get",
    fields: { id: "guid", ...termSummary, createdDateTime: text },
    label: { en: "Check a term’s labels", es: "Consultar etiquetas de un término", ja: "用語のラベルを確認" },
    description: "Check one term’s labels, default names and dates in the selected term set.",
    terms: "term labels languages etiquetas término idiomas 用語 ラベル 言語",
  }),
  defineRead({
    ...taxonomy, ...inTerm, op: "sharepoint.taxonomy.children", path: term + "/children",
    operationId: "sites.termStore.sets.terms.ListChildren", documentation: "termstore-term-list-children",
    fields: termSummary,
    label: { en: "List narrower terms", es: "Ver términos secundarios", ja: "下位の用語一覧" },
    description: "Read immediate child labels and languages under one top-level term.",
    terms: "child terms hierarchy términos secundarios jerarquía 子用語 階層",
  }),
  defineRead({
    ...taxonomy, ...inSet, op: "sharepoint.taxonomy.relations", path: set + "/relations",
    operationId: "sites.termStore.sets.ListRelations", documentation: "termstore-term-list-relations",
    fields: { relationship: "string" },
    label: { en: "Check how a set reuses terms", es: "Ver cómo se reutilizan términos en el conjunto", ja: "用語セットの再利用関係を確認" },
    description: "List pin and reuse relationship types directly under one set without following linked terms.",
    terms: "set term relations pin reuse conjunto relaciones anclar reutilizar 用語セット 関係 ピン留め 再利用",
  }),
  defineRead({
    ...taxonomy, ...inTerm, op: "sharepoint.taxonomy.termRelations", path: term + "/relations",
    operationId: "sites.termStore.sets.terms.ListRelations", documentation: "termstore-term-list-relations",
    fields: { relationship: "string" },
    label: { en: "Check how a term is reused", es: "Consultar la reutilización de un término", ja: "用語の再利用関係を確認" },
    description: "Read pin or reuse relationship types for one term without following other sites or sets.",
    terms: "term reuse pin relations término reutilizar anclar relaciones 用語 再利用 ピン留め 関係",
  }),
];

// The group-scoped route accepts the set issued by the group listing. The
// term comes from a separate, reverified set. Both references must resolve
// to the same site and set IDs before Graph sees the four selectors.
const inGroupTerm = {
  args: { ...inSetGroup.args, termId: "guid" },
  ids: { ...inSetGroup.ids, "term-id": "termId" },
  consumes: { ...inSetGroup.consumes, termId: {
    kind: "sharepoint.taxonomy.terms", from: ["sharepoint.taxonomy.terms"], parents: ["siteId", "setId"],
  } },
  example: { ...inSetGroup.example, termId: guid },
} as const;
const activity = {
  documentation: "itemactivity-list", fields: { activityDateTime: "string" },
  // Both references disallow query options. Bound the page locally.
  skipSelect: true, skipTop: true,
} as const;
const siteStats = {
  ...base, ...inSite, topic: "sharepoint.sites", paging: "single", documentation: "itemanalytics-get",
  fields: {
    access: { actionCount: "number", actorCount: "number" },
    incompleteData: { optional: { nullable: { missingDataBeforeDateTime: text, wasThrottled: flag } } },
  },
} as const;

export const pendingSiteReads: readonly ReadContract[] = [
  defineRead({
    ...taxonomy, ...inGroupTerm, op: "sharepoint.taxonomy.groupTerm",
    path: group + "/sets/{set-id}/terms/{term-id}", operationId: "sites.termStore.groups.sets.GetTerms",
    paging: "single", documentation: "termstore-term-get",
    fields: { id: "guid", ...termSummary, createdDateTime: text },
    label: { en: "Check a term within its group", es: "Consultar un término en su grupo", ja: "グループ内の用語を確認" },
    description: "Check a term’s labels and dates in its original site, group and set. Use the set from the group listing.",
    terms: "term group labels taxonomy grupo términos etiquetas taxonomía 用語 グループ ラベル 分類",
  }),
  defineRead({
    ...items, ...inItem, op: "sharepoint.items.file", path: item + "/driveItem",
    operationId: "sites.lists.items.GetDriveItem", documentation: "driveitem-get", paging: "single",
    localItem: true, matchArgs: { "sharepointIds.listId": "listId", "sharepointIds.listItemId": "itemId" },
    fields: { name: "string", size: "number", ...dates },
    label: { en: "Check a library item’s file details", es: "Ver detalles del archivo de la biblioteca", ja: "ライブラリ項目のファイル情報を確認" },
    description: "Read the name, size and dates of the selected library item without opening its contents or returning links.",
    terms: "library file folder size dates biblioteca archivo carpeta tamaño fechas ライブラリ ファイル フォルダー サイズ 日付",
  }),
  defineRead({
    ...lists, ...inList, ...activity, op: "sharepoint.lists.activity", path: list + "/activities",
    operationId: "v1.0:api/itemactivity-list.md#GET /sites/{}/lists/{}/activities",
    label: { en: "Check recent list activity times", es: "Ver horas de actividad reciente de la lista", ja: "リストの最近の活動時刻を確認" },
    description: "Read recent activity times for a selected list or library without names or item contents.",
    terms: "list library recent activity times lista biblioteca actividad reciente horas リスト ライブラリ 最近 アクティビティ 時刻",
  }),
  defineRead({
    ...items, ...inItem, ...activity, op: "sharepoint.items.activity", path: item + "/activities",
    operationId: "v1.0:api/itemactivity-list.md#GET /sites/{}/lists/{}/items/{}/activities",
    label: { en: "Check recent item activity times", es: "Ver horas de actividad reciente del elemento", ja: "項目の最近の活動時刻を確認" },
    description: "Read recent activity times for one item in a list or library without revealing who was involved.",
    terms: "item recent activity times elemento actividad reciente horas 項目 最近 アクティビティ 時刻",
  }),
  defineRead({
    ...siteStats, op: "sharepoint.sites.views", path: site + "/analytics/allTime",
    operationId: "sites.analytics.GetAllTime",
    label: { en: "Check total site views", es: "Ver visitas totales del sitio", ja: "サイトの累計閲覧数を確認" },
    description: "Check total views, distinct viewer count and any data gaps for one site without viewer identities.",
    terms: "site total views viewers analytics visitas totales sitio visitantes サイト 閲覧数 合計 分析",
  }),
  defineRead({
    ...siteStats, op: "sharepoint.sites.weekViews", path: site + "/analytics/lastSevenDays",
    operationId: "sites.analytics.GetLastSevenDays",
    label: { en: "Check site views over seven days", es: "Ver visitas del sitio de los últimos siete días", ja: "サイトの過去7日間の閲覧数を確認" },
    description: "Check views, distinct viewer count and any data gaps for the past seven days on one site.",
    terms: "site week views analytics visitas sitio semana visitantes サイト 週間 閲覧数 分析",
  }),
];

const branchLabels = {
  "sharepoint.taxonomy.branch": ["Browse child terms in a site term set", "Explorar términos secundarios del sitio", "サイトの用語セットで下位用語を参照"],
  "sharepoint.taxonomy.descendant": ["Check a child term’s labels and dates", "Ver etiquetas y fechas de un término secundario", "下位用語のラベルと日付を確認"],
  "sharepoint.taxonomy.branchRelations": ["Check how a child term is reused", "Ver cómo se reutiliza un término secundario", "下位用語の再利用関係を確認"],
} as const;

export const heldBranchReads: readonly ReadContract[] = Object.freeze(siteBranchSpecs().map(spec => {
  const [en, es, ja] = branchLabels[spec.op];
  return defineRead({ ...spec, label: { en, es, ja }, example: { ...inSite.example, setId: guid, termId: guid },
    description: en + ". Use protected references from the selected site and term set. Linked terms are excluded.",
    terms: "child terms hierarchy labels términos secundarios jerarquía 用語 階層" });
}));
