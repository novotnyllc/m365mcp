import assert from "node:assert/strict";
import test from "node:test";
import { requiresSource } from "../../apps/m365/src/scoped-read-intent.ts";
import { evidenceReads, extraReads } from "@m365mcp/graph/src/registry.ts";
import { createWorkloadDiscovery, discoveryOption } from "../../apps/m365/src/discovery.ts";

// Inject the reviewed descriptors without changing release or program selection.
const tasks = {
  "onenote.me.recent": ["Recently used notebooks in OneNote", "Blocs recientes de OneNote", "OneNoteで最近開いたノートブック"],
  "sharepoint.terms.languages": ["Languages in the global term store", "Idiomas del almacén global de términos", "グローバル用語ストアの言語"],
  "sharepoint.terms.groups": ["Look up a global term group by name", "Busca el grupo global de términos por nombre", "名前でグローバル用語グループを検索"],
  "sharepoint.terms.group": ["Details of the global term group", "Detalles del grupo de términos global", "グローバル用語グループの詳細"],
  "sharepoint.terms.sets": ["Which term sets belong to this global group?", "Conjuntos de términos del grupo global", "グローバル用語グループのセット一覧"],
  "sharepoint.terms.set": ["Names of this global term set", "Nombres del conjunto de términos global", "このグローバル用語セットの名称"],
  "sharepoint.terms.terms": ["Root terms in the global set", "Términos raíz del conjunto global", "グローバル用語セットの最上位の用語"],
  "sharepoint.terms.children": ["Child terms under a global term", "Términos hijos del término global", "グローバル用語の子用語一覧"],
  "sharepoint.terms.term": ["Labels for the global term", "Etiquetas del término global", "グローバル用語の表示名"],
  "sharepoint.terms.groupTerm": ["Details of a term in its global group", "Un término dentro del grupo global", "グローバルグループ内の用語の詳細"],
  "sharepoint.terms.relations": ["Reuse relationships in a global term set", "Relaciones del conjunto global de términos", "グローバル用語セットの再利用関係"],
  "sharepoint.terms.termRelations": ["Reuse relationships for the global term", "Relaciones de un término global", "グローバル用語の再利用関係"],
  "sharepoint.taxonomy.branch": ["Browse child terms of a site term set", "Términos hijos del conjunto del sitio", "サイトの用語セットの子用語一覧"],
  "sharepoint.taxonomy.descendant": ["Labels of the selected child term on this site", "Etiquetas de un término hijo del sitio", "サイトの子用語のラベル"],
  "sharepoint.taxonomy.branchRelations": ["Reuse relations of this site's child term", "Relaciones de un término hijo del sitio", "サイト内の子用語の再利用関係"],
  "teams.associatedTeams": ["Teams associated with me, including shared channels", "Equipos asociados conmigo por canales compartidos", "共有チャネル経由で関連するチーム"],
  "teams.myChatMembers": ["Who participates in the chat selected from my chat list?", "Participantes del chat de mi lista de chats", "自分のチャット一覧で選んだチャットのメンバー"],
  "teams.myChannelAccess": ["Can I access this Teams channel?", "¿Tengo acceso a este canal de Teams?", "このTeamsチャネルに自分がアクセスできますか"],
  "tasks.todo.attachmentText": ["Plain text of this To Do attachment", "Texto del archivo adjunto de To Do", "To Doの添付ファイルのテキスト"],
  "tasks.planner.requirements": ["Completion requirements for a Planner task", "Requisitos para completar esta tarea de Planner", "Plannerタスクの完了要件"],
  "files.sharing.status": ["Is this OneDrive file marked as shared?", "¿Está compartido este archivo de OneDrive?", "このOneDriveファイルの共有状態"],
  "files.sharing.roles": ["Sharing roles on my OneDrive file", "Roles de uso compartido de mi archivo de OneDrive", "OneDriveのファイルの共有ロール"],
};

const parents = {
  groups: ["in the Microsoft 365 group", "del grupo de Microsoft 365", "Microsoft 365グループの"],
  sites: ["on the SharePoint site", "del sitio de SharePoint", "SharePointサイトの"],
  me: ["across my accessible notebooks", "en mis blocs accesibles", "アクセスできるノートブック全体の"],
};
for (const [suffix, en, es, ja] of [
  ["notebooks", "all notebooks", "todos los blocs", "ノートブック一覧"],
  ["sectionGroups", "section groups", "grupos de secciones", "セクショングループ一覧"],
  ["sections", "all sections", "todas las secciones", "セクション一覧"],
  ["pages", "page titles", "títulos de páginas", "ページタイトル一覧"],
  ["notebookGroups", "section groups in this notebook", "grupos de secciones de este bloc", "ノートブックのセクショングループ一覧"],
  ["notebookSections", "sections of this notebook", "secciones del bloc", "ノートブックのセクション一覧"],
  ["childGroups", "nested section groups", "subgrupos de secciones", "入れ子のセクショングループ一覧"],
  ["groupSections", "sections in the section group", "secciones del grupo de secciones", "セクショングループのセクション一覧"],
  ["sectionPages", "page titles under this section", "títulos de páginas de esta sección", "セクションのページタイトル一覧"],
  ["notebook", "this notebook", "este bloc", "このノートブック"],
  ["sectionGroup", "one section group", "un grupo de secciones", "このセクショングループ"],
  ["section", "this section", "esta sección", "このセクション"],
  ["page", "this page title", "el título de esta página", "このページのタイトル"],
]) {
  for (const [location, [a, b, c]] of Object.entries(parents)) {
    if (location === "me" && !["sectionGroups", "sections", "pages"].includes(suffix)) continue;
    tasks["onenote." + location + "." + suffix] = [
      "Show " + en + " in OneNote " + a, "Ver " + es + " en OneNote " + b, "OneNoteで" + c + ja + "を確認",
    ];
  }
}

const catalog = evidenceReads.filter(r => extraReads.includes(r) || Object.hasOwn(tasks, r.right.id));
const discovery = createWorkloadDiscovery(catalog.map(discoveryOption));
const rights = catalog.map(r => r.right);
async function query(id, state, locale, task) {
  const grant = {
    rev: "test", rights: rights.filter(r => state === "on" || r.id !== id),
    eligible: rights.filter(r => state !== "hidden" || r.id !== id).map(r => ({ ...r, status: r.id === id ? state : "on" })),
    recheck() {}, dispatch() { assert.fail("Unexpected dispatch"); },
  };
  return discovery.discover(grant, { locale, task }, {}).catch(e => {
    assert.equal(e.code, "unavailable");
    return "";
  });
}
test("site branch relationships require source evidence independently of child labels", () => {
  assert.equal(requiresSource("sharepoint.taxonomy.branchRelations"), true);
  assert.equal(requiresSource("sharepoint.taxonomy.relations"), false);
});

const locales = ["en", "es", "ja"];
test("a group page listing cannot substitute for the separate body read", async () => {
  const tasks = ["Read the body of this OneNote page in the Microsoft 365 group", "Texto de la página de OneNote del grupo de Microsoft 365", "Microsoft 365グループのOneNoteページ本文"];
  for (const [i, locale] of locales.entries()) {
    const result = await query("onenote.groups.text", "hidden", locale, tasks[i]);
    assert.equal(result, "");
  }
});

for (const [id, prompts] of Object.entries(tasks)) {
  test("localized read routing preserves the selected source for " + id, async () => {
    const { operation } = catalog.find(r => r.right.id === id);
    for (const [i, locale] of locales.entries()) {
      for (const task of [prompts[i], operation.label[locale]]) {
        const on = await query(id, "on", locale, task);
        assert.equal(on.split("\n")[1]?.split("(")[0], id, task);
        const off = await query(id, "off", locale, task);
        assert.equal(off.split("\n")[1], id + " " + operation.label[locale] + " off", task);
        assert.doesNotMatch(off, / -> |args |example /);
        const pending = await query(id, "admin-pending", locale, task);
        const guidance = ["Wait for administrator approval.", "Espera la aprobación del administrador.", "管理者の承認をお待ちください。"];
        assert.equal(pending, ["rev test", id + " " + operation.label[locale] + " admin-pending", guidance[i]].join("\n"), task);
        assert.doesNotMatch(pending, / -> |args |example |intentId/);
        assert.doesNotMatch(await query(id, "hidden", locale, task), /\w+\.\w+| -> /, task);
      }
    }
  });
}

for (const [id, ...prompts] of [
  ["onenote.sites.pages", "Show OneNote pages from a SharePoint site and a Microsoft 365 group", "Páginas de OneNote del sitio y del grupo de Microsoft 365", "SharePointサイトとMicrosoft 365グループのOneNoteページ一覧"],
  ["onenote.groups.pages", "Read links from this OneNote page in the Microsoft 365 group", "Enlaces de la página de OneNote del grupo de Microsoft 365", "Microsoft 365グループのOneNoteページのリンク"],
  ["onenote.sites.notebook", "Create a OneNote notebook on the SharePoint site", "Crea un bloc de OneNote en el sitio SharePoint", "SharePointサイトにOneNoteノートブックを作成して"],
  ["sharepoint.terms.group", "List all global term groups", "Ver todos los grupos de términos globales", "グローバル用語グループ一覧"],
  ["sharepoint.terms.sets", "List global and site term sets", "Conjuntos de términos globales y del sitio", "グローバルとサイトの用語セット一覧"],
  ["sharepoint.terms.languages", "Change the languages in the global term store", "Cambia los idiomas del almacén global de términos", "グローバル用語ストアの言語を変更して"],
  ["files.sharing.roles", "Show the names behind the sharing roles on my OneDrive file", "Nombres de usuarios por rol en mi archivo compartido de OneDrive", "OneDriveファイルの共有ロールとユーザー名"],
  ["files.sharing.roles", "Show Sam's sharing roles on my OneDrive file", "Roles de acceso compartido de Ana en mi archivo de OneDrive", "OneDriveファイルで田中さんの共有ロール"],
  ["teams.myChannelAccess", "Can another member access my Teams channel?", "¿Tiene acceso otro miembro a mi canal de Teams?", "他のメンバーが私のチャネルにアクセスできますか"],
  ["tasks.todo.attachmentText", "Read the text of a PDF attachment in To Do", "Texto de un adjunto PDF de To Do", "To DoのPDF添付テキスト"],
  ["tasks.planner.requirements", "Change the completion requirements on this Planner task", "Edita los requisitos de esa tarea de Planner", "Plannerタスクの完了条件を変更して"],
]) {
  test("incompatible ownership, fields or actions stay quiet for " + id, async () => {
    for (const [i, locale] of locales.entries()) {
      for (const state of ["on", "off", "admin-pending", "hidden"]) {
        const result = await query(id, state, locale, prompts[i]);
        assert.doesNotMatch(result, /\w+\.\w+| -> | off\n/, prompts[i]);
      }
    }
  });
}
