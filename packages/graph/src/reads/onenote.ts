import { defineRead, type ReadContract } from "../contracts.ts";

// Notes.Read covers this whole read flow without granting creation. The Owner
// role is independent of whether the notebook is visible to other people.
const get = {
  source: "OneNote", revision: "1", scope: "Notes.Read", effect: "read", target: "me",
  version: "v1.0", method: "GET",
} as const;
const list = { ...get, paging: "page", pagingKey: "$skip" } as const;
const item = { ...get, paging: "single" } as const;
const name = { id: "id", displayName: { nullable: "string" } } as const;
const notebook = { ...name, isShared: { nullable: "boolean" }, isDefault: { nullable: "boolean" } } as const;
const section = { ...name, isDefault: { nullable: "boolean" } } as const;
const date = { nullable: "string" } as const;
const dates = { createdDateTime: date, lastModifiedDateTime: date } as const;
const page = { id: "id", title: { nullable: "string" }, lastModifiedDateTime: date } as const;

const byNotebook = {
  args: { notebookId: "id" }, ids: { "notebook-id": "notebookId" },
  consumes: { notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] } },
  example: { notebookId: "1-00000000-0000-4000-8000-000000000001" },
} as const;

// Each resource has a unique ID and a documented /me route taking only
// that ID. Only references traced back to the notebook list can reach it.
const byGroup = {
  args: { groupId: "id" }, ids: { "sectionGroup-id": "groupId" },
  consumes: { groupId: {
    kind: "onenote.sectionGroup", from: ["onenote.notebookGroups", "onenote.childGroups"], global: true,
  } },
  example: { groupId: "1-00000000-0000-4000-8000-000000000002" },
} as const;
const bySection = {
  args: { sectionId: "id" }, ids: { "onenoteSection-id": "sectionId" },
  consumes: { sectionId: {
    kind: "onenote.section", from: ["onenote.notebookSections", "onenote.groupSections"], global: true,
  } },
  example: { sectionId: "1-00000000-0000-4000-8000-000000000003" },
} as const;
const byPage = {
  args: { pageId: "id" }, ids: { "onenotePage-id": "pageId" },
  consumes: { pageId: { kind: "onenote.page", from: ["onenote.pages"], global: true } },
  example: { pageId: "1-00000000-0000-4000-8000-000000000004" },
} as const;
const inNotebook = {
  ...byNotebook, expandParent: "parentNotebook", matchArgs: { "parentNotebook.id": "notebookId" },
} as const;
const inGroup = {
  ...byGroup, expandParent: "parentSectionGroup", matchArgs: { "parentSectionGroup.id": "groupId" },
} as const;
const groups = { topic: "onenote.groups", fields: name, produces: { field: "id", kind: "onenote.sectionGroup" } };
const sections = { topic: "onenote.sections", fields: section, produces: { field: "id", kind: "onenote.section" } };

export const reads: readonly ReadContract[] = [
  defineRead({
    ...list, op: "onenote.notebooks", topic: "onenote.notebooks",
    label: { en: "List my OneNote notebooks", es: "Ver mis blocs de OneNote", ja: "自分の OneNote ノートブック一覧" },
    description: "List notebook names, default status and sharing status where you have the Owner role.",
    terms: "owned notebooks sharing blocs propios compartidos 所有 ノートブック 共有", example: { limit: 5 },
    path: "/me/onenote/notebooks", operationId: "me.onenote.ListNotebooks", documentation: "onenote-list-notebooks",
    ownNotebook: true, fields: notebook, produces: { field: "id", kind: "onenote.notebook" },
  }),
  defineRead({
    ...item, ...byNotebook, op: "onenote.notebook", topic: "onenote.notebooks",
    label: { en: "Check a notebook", es: "Consultar un bloc de notas", ja: "ノートブックの確認" },
    description: "Check a selected notebook’s name, sharing status, default status and dates while you have the Owner role.",
    terms: "notebook details dates detalles del bloc fechas ノートブック 詳細 日時",
    path: "/me/onenote/notebooks/{notebook-id}", operationId: "me.onenote.GetNotebooks", documentation: "notebook-get",
    ownNotebook: true, fields: { ...notebook, ...dates },
  }),
  defineRead({
    ...list, ...inNotebook, ...groups, op: "onenote.notebookGroups",
    label: { en: "List notebook section groups", es: "Ver grupos de secciones del bloc", ja: "ノートブックのセクション グループ一覧" },
    description: "Read section group names in a notebook listed with the Owner role.",
    terms: "notebook groups grupos del bloc ノートブック グループ",
    path: "/me/onenote/notebooks/{notebook-id}/sectionGroups",
    operationId: "me.onenote.notebooks.ListSectionGroups", documentation: "notebook-list-sectiongroups",
  }),
  defineRead({
    ...list, ...inGroup, ...groups, op: "onenote.childGroups",
    label: { en: "List nested section groups", es: "Ver subgrupos de secciones", ja: "下位のセクション グループ一覧" },
    description: "Read the names of section groups inside a selected section group.",
    terms: "nested section groups grupos anidados サブグループ 階層",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}/sectionGroups",
    operationId: "me.onenote.sectionGroups.ListSectionGroups", documentation: "sectiongroup-list-sectiongroups",
  }),
  defineRead({
    ...item, ...byGroup, op: "onenote.group", topic: "onenote.groups",
    label: { en: "Check a section group", es: "Consultar un grupo de secciones", ja: "セクション グループの確認" },
    description: "Read the name and creation and modification dates of one selected section group.",
    terms: "section group dates fechas del grupo セクション グループ 日時",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}", fields: { ...name, ...dates },
    operationId: "me.onenote.GetSectionGroups", documentation: "sectiongroup-get",
  }),
  defineRead({
    ...list, ...inNotebook, ...sections, op: "onenote.notebookSections",
    label: { en: "List notebook sections", es: "Ver secciones del bloc", ja: "ノートブックのセクション一覧" },
    description: "Read section names and default status in a notebook listed with the Owner role.",
    terms: "notebook sections secciones del bloc ノートブック セクション",
    path: "/me/onenote/notebooks/{notebook-id}/sections",
    operationId: "me.onenote.notebooks.ListSections", documentation: "notebook-list-sections",
  }),
  defineRead({
    ...list, ...inGroup, ...sections, op: "onenote.groupSections",
    label: { en: "List sections in a group", es: "Ver secciones de un grupo", ja: "グループ内のセクション一覧" },
    description: "Read section names and default status inside a selected section group.",
    terms: "group sections secciones del grupo グループ内 セクション",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}/sections",
    operationId: "me.onenote.sectionGroups.ListSections", documentation: "sectiongroup-list-sections",
  }),
  defineRead({
    ...item, ...bySection, op: "onenote.section", topic: "onenote.sections",
    label: { en: "Check a section", es: "Consultar una sección", ja: "セクションの確認" },
    description: "Read one selected section’s name, default status and dates.",
    terms: "section dates fechas de sección セクション 詳細 日時",
    path: "/me/onenote/sections/{onenoteSection-id}", fields: { ...section, ...dates },
    operationId: "me.onenote.GetSections", documentation: "onenotesection-get",
  }),
  defineRead({
    ...list, ...bySection, op: "onenote.pages", topic: "onenote.pages",
    label: { en: "List page titles in a section", es: "Ver títulos de páginas de una sección", ja: "セクションのページ タイトル一覧" },
    description: "Read page titles and last modification dates in a selected section. Page bodies are excluded.",
    terms: "page titles modified títulos de páginas modificadas ページ タイトル 更新日時",
    path: "/me/onenote/sections/{onenoteSection-id}/pages", fields: page,
    operationId: "me.onenote.sections.ListPages", documentation: "section-list-pages",
    expandParent: "parentSection", matchArgs: { "parentSection.id": "sectionId" },
    produces: { field: "id", kind: "onenote.page" },
  }),
  defineRead({
    ...item, op: "onenote.page", topic: "onenote.pages",
    label: { en: "Check page details", es: "Consultar detalles de página", ja: "ページの詳細を確認" },
    description: "Read one selected page’s title and creation and modification dates. Page bodies are excluded.",
    terms: "page metadata title metadatos de página título ページ 情報 タイトル",
    path: "/me/onenote/pages/{onenotePage-id}", fields: { ...page, createdDateTime: date },
    operationId: "me.onenote.GetPages", documentation: "page-get",
    ...byPage,
  }),
  defineRead({
    ...item, ...byPage, op: "onenote.text", topic: "onenote.pages",
    label: { en: "Read OneNote page text", es: "Leer el texto de una página de OneNote", ja: "OneNote ページの本文を読む" },
    description: "Read plain text from one selected page. Links, images, attachments and complex formatting are excluded.",
    terms: "page body text contenido texto de página ページ 本文 テキスト",
    path: "/me/onenote/pages/{onenotePage-id}/content", operationId: "me.onenote.GetPagesContent", documentation: "page-get",
    binary: "noteText", fields: { text: "string" },
  }),
];
