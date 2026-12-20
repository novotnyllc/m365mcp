import { noteResourceSpec } from "../onenote-resource.ts";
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
const sharedPage = {
  ...byPage, consumes: { pageId: { kind: "onenote.sharedPage", from: ["onenote.sharedPages"], global: true } },
} as const;
const inNotebook = {
  ...byNotebook, expandParent: "parentNotebook", matchArgs: { "parentNotebook.id": "notebookId" },
} as const;
const inGroup = {
  ...byGroup, expandParent: "parentSectionGroup", matchArgs: { "parentSectionGroup.id": "groupId" },
} as const;
const groups = { topic: "onenote.groups", fields: name, produces: { field: "id", kind: "onenote.sectionGroup" } };
const sections = { topic: "onenote.sections", fields: section, produces: { field: "id", kind: "onenote.section" } };


// Shared-in notebooks require a separate permission and disjoint reference
// kinds throughout the hierarchy. They cannot supply owner-only operations.
const sharedList = { ...list, scope: "Notes.Read.All" } as const;
const sharedItem = { ...item, scope: "Notes.Read.All" } as const;
const sharedBook = {
  ...byNotebook, consumes: { notebookId: { kind: "onenote.sharedNotebook", from: ["onenote.sharedNotebooks"] } },
} as const;
const sharedGroup = {
  ...byGroup, consumes: { groupId: {
    kind: "onenote.sharedSectionGroup", from: ["onenote.sharedNotebookGroups", "onenote.sharedChildGroups"], global: true,
  } },
} as const;
const sharedSection = {
  ...bySection, consumes: { sectionId: {
    kind: "onenote.sharedSection", from: ["onenote.sharedNotebookSections", "onenote.sharedGroupSections"], global: true,
  } },
} as const;
const inSharedBook = { ...inNotebook, ...sharedBook };
const inSharedGroup = { ...inGroup, ...sharedGroup };
const sharedGroups = { topic: "onenote.sharedGroups", fields: name, produces: { field: "id", kind: "onenote.sharedSectionGroup" } };
const sharedSections = { topic: "onenote.sharedSections", fields: section, produces: { field: "id", kind: "onenote.sharedSection" } };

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
  defineRead({
    ...sharedList, op: "onenote.sharedNotebooks", topic: "onenote.sharedNotebooks",
    label: { en: "List notebooks shared with me", es: "Ver blocs compartidos conmigo", ja: "自分と共有されたノートブック一覧" },
    description: "List shared notebooks where you are a reader or contributor, including default and sharing status.",
    terms: "shared notebook reader contributor bloc compartido lector 共有 ノートブック 閲覧者", example: { limit: 5 },
    path: "/me/onenote/notebooks", operationId: "me.onenote.ListNotebooks", documentation: "onenote-list-notebooks",
    sharedNotebook: true, fields: notebook, produces: { field: "id", kind: "onenote.sharedNotebook" },
  }),
  defineRead({
    ...sharedItem, ...sharedBook, op: "onenote.sharedNotebook", topic: "onenote.sharedNotebooks",
    label: { en: "Check a notebook shared with me", es: "Consultar un bloc compartido conmigo", ja: "共有されたノートブックの確認" },
    description: "Check one shared notebook’s name, default status and dates while you are a reader or contributor.",
    terms: "shared notebook dates fechas del bloc compartido 共有 ノートブック 日時",
    path: "/me/onenote/notebooks/{notebook-id}", operationId: "me.onenote.GetNotebooks", documentation: "notebook-get",
    sharedNotebook: true, fields: { ...notebook, ...dates },
  }),
  defineRead({
    ...sharedList, ...inSharedBook, ...sharedGroups, op: "onenote.sharedNotebookGroups",
    label: { en: "List shared notebook groups", es: "Ver grupos del bloc compartido", ja: "共有ノートブックのグループ一覧" },
    description: "Read section group names in a notebook shared with you.",
    terms: "shared groups grupos compartidos 共有 グループ",
    path: "/me/onenote/notebooks/{notebook-id}/sectionGroups",
    operationId: "me.onenote.notebooks.ListSectionGroups", documentation: "notebook-list-sectiongroups",
  }),
  defineRead({
    ...sharedList, ...inSharedGroup, ...sharedGroups, op: "onenote.sharedChildGroups",
    label: { en: "List nested shared groups", es: "Ver subgrupos compartidos", ja: "共有された下位グループ一覧" },
    description: "Read the names of nested groups inside a shared section group.",
    terms: "shared subgroups subgrupos compartidos 共有 サブグループ",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}/sectionGroups",
    operationId: "me.onenote.sectionGroups.ListSectionGroups", documentation: "sectiongroup-list-sectiongroups",
  }),
  defineRead({
    ...sharedItem, ...sharedGroup, op: "onenote.sharedGroup", topic: "onenote.sharedGroups",
    label: { en: "Check a shared section group", es: "Consultar un grupo compartido", ja: "共有セクション グループの確認" },
    description: "Read one shared section group’s name and dates.",
    terms: "shared group dates fechas del grupo compartido 共有 グループ 日時",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}", fields: { ...name, ...dates },
    operationId: "me.onenote.GetSectionGroups", documentation: "sectiongroup-get",
  }),
  defineRead({
    ...sharedList, ...inSharedBook, ...sharedSections, op: "onenote.sharedNotebookSections",
    label: { en: "List shared notebook sections", es: "Ver secciones del bloc compartido", ja: "共有ノートブックのセクション一覧" },
    description: "Read section names and default status in a notebook shared with you.",
    terms: "shared notebook sections secciones del bloc compartido 共有 ノートブック セクション",
    path: "/me/onenote/notebooks/{notebook-id}/sections",
    operationId: "me.onenote.notebooks.ListSections", documentation: "notebook-list-sections",
  }),
  defineRead({
    ...sharedList, ...inSharedGroup, ...sharedSections, op: "onenote.sharedGroupSections",
    label: { en: "List sections in a shared group", es: "Ver secciones de un grupo compartido", ja: "共有グループ内のセクション一覧" },
    description: "Read section names and default status inside a shared section group.",
    terms: "shared group sections secciones del grupo compartido 共有 グループ内 セクション",
    path: "/me/onenote/sectionGroups/{sectionGroup-id}/sections",
    operationId: "me.onenote.sectionGroups.ListSections", documentation: "sectiongroup-list-sections",
  }),
  defineRead({
    ...sharedItem, ...sharedSection, op: "onenote.sharedSection", topic: "onenote.sharedSections",
    label: { en: "Check a shared section", es: "Consultar una sección compartida", ja: "共有セクションの確認" },
    description: "Read a shared section’s name, default status and dates.",
    terms: "shared section dates fechas de sección compartida 共有 セクション 日時",
    path: "/me/onenote/sections/{onenoteSection-id}", fields: { ...section, ...dates },
    operationId: "me.onenote.GetSections", documentation: "onenotesection-get",
  }),
  defineRead({
    ...sharedList, ...sharedSection, op: "onenote.sharedPages", topic: "onenote.sharedPages",
    label: { en: "List shared page titles", es: "Ver títulos de páginas compartidas", ja: "共有ページのタイトル一覧" },
    description: "Read page titles and modification dates in a shared section. Page bodies are excluded.",
    terms: "shared page titles títulos de páginas compartidas 共有 ページ タイトル",
    path: "/me/onenote/sections/{onenoteSection-id}/pages", fields: page,
    operationId: "me.onenote.sections.ListPages", documentation: "section-list-pages",
    expandParent: "parentSection", matchArgs: { "parentSection.id": "sectionId" },
    produces: { field: "id", kind: "onenote.sharedPage" },
  }),
  defineRead({
    ...sharedItem, ...sharedPage, op: "onenote.sharedPage", topic: "onenote.sharedPages",
    label: { en: "Check shared page details", es: "Consultar una página compartida", ja: "共有ページの詳細を確認" },
    description: "Read one shared page’s title and dates. Page bodies are excluded.",
    terms: "shared page details página compartida detalles 共有 ページ 詳細",
    path: "/me/onenote/pages/{onenotePage-id}", fields: { ...page, createdDateTime: date },
    operationId: "me.onenote.GetPages", documentation: "page-get",
  }),
  defineRead({
    ...sharedItem, ...sharedPage, op: "onenote.sharedText", topic: "onenote.sharedPages",
    label: { en: "Read shared OneNote page text", es: "Leer texto de una página compartida de OneNote", ja: "共有 OneNote ページの本文を読む" },
    description: "Read plain text from one page shared with you. Links, images, attachments and complex formatting are excluded.",
    terms: "shared page body text texto de página compartida 共有 ページ 本文 テキスト",
    path: "/me/onenote/pages/{onenotePage-id}/content", operationId: "me.onenote.GetPagesContent", documentation: "page-get",
    binary: "noteText", fields: { text: "string" },
  }),
];

// Evidence only. The application reviews each new resource grant separately.
const resourceExample = { ...byNotebook.example, ...bySection.example, ...byPage.example, index: 1, image: false };
const resourceTerms = "OneNote attachment plain text image JPEG archivo adjunto imagen texto 添付ファイル 画像 テキスト";
const resourceDescription = " Choose image=true for a small JPEG or false for a plain text file. Count images and files from 1 to 10 in page order.";
export const resourceReads: readonly ReadContract[] = Object.freeze([
  defineRead({
    ...item, ...noteResourceSpec(false), topic: "onenote.pages",
    label: { en: "Read a OneNote attachment or image", es: "Leer un adjunto o una imagen de OneNote", ja: "OneNote の添付ファイルや画像を読む" },
    description: "Read one item on a page in a direct section of a notebook you own." + resourceDescription,
    terms: resourceTerms, example: resourceExample,
  }),
  defineRead({
    ...sharedItem, ...noteResourceSpec(true), topic: "onenote.sharedPages",
    label: { en: "Read a shared OneNote attachment or image", es: "Leer un adjunto o una imagen compartidos de OneNote",
      ja: "共有 OneNote の添付ファイルや画像を読む" },
    description: "Read one item on a page in a direct section of a notebook shared with you." + resourceDescription,
    terms: "shared compartidos 共有 " + resourceTerms, example: resourceExample,
  }),
]);
