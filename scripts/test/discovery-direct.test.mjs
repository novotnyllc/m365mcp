import assert from "node:assert/strict";
import test from "node:test";
import { evidenceReads, extraReads } from "@m365mcp/graph/src/registry.ts";
import { release } from "../../apps/m365/src/release-selection.ts";
import { selectors } from "./discovery-selectors.mjs";
import { selectorOnly } from "../../apps/m365/src/selector-read-intent.ts";
import { directOnly } from "../../apps/m365/src/direct-read-intent.ts";

const scopes = new Map();
const identity = ["using my signed-in ID", "con el identificador de mi sesión", "サインイン中のIDで"];
function add(id, phrase, authority = []) {
  scopes.set(id, phrase.map((text, i) => i === 2 ? (authority[i] ?? "") + text : [text, authority[i]].filter(Boolean).join(" ")));
}
for (const [id, ...names] of [
  ["lists", "All To Do lists", "Todas las listas de To Do", "To Doのリスト一覧"],
  ["list", "Status of a To Do list", "Estado de esta lista de To Do", "To Doのリストの状態"],
  ["listDelta", "To Do list changes", "Cambios de listas de To Do", "To Doリストの差分"],
  ["tasks", "Tasks from the chosen To Do list", "Tareas en la lista elegida de To Do", "To Doリストのタスク一覧"],
  ["taskDelta", "To Do task changes", "Cambios de tareas de To Do", "To Doのタスクの差分"],
  ["task", "Status of this To Do task", "Estado de la tarea de To Do", "To Doタスクの状態"],
  ["checklist", "Checklist for this To Do task", "Pasos en la tarea de To Do", "To Doタスクのチェックリスト"],
  ["step", "Details of one To Do step", "Detalle de un paso de To Do", "To Doステップの詳細"],
  ["references", "To Do task references", "Referencias de la tarea de To Do", "To Doのタスクの参照一覧"],
  ["reference", "A single To Do task reference", "Una referencia de la tarea de To Do", "To Doのタスクの参照情報"],
  ["attachments", "To Do attachments", "Adjuntos de To Do", "To Doの添付一覧"],
  ["attachment", "A To Do attachment", "Un adjunto de To Do", "To Doの添付情報"],
  ["attachmentText", "Plain text from a To Do attachment", "Texto de un adjunto de To Do", "To Doの添付テキスト"],
]) add("tasks.todo.self." + id, names, identity);
for (const [id, ...names] of [
  ["plans", "Planner plans shared with me", "Planes de Planner compartidos conmigo", "自分と共有されたPlannerプラン一覧"],
  ["assigned", "Planner tasks assigned to me", "Tareas asignadas de Planner", "Plannerの担当タスク一覧"],
  ["myDay", "Planner My Day tasks", "Mi día de Planner", "Plannerの今日の予定一覧"],
  ["favorites", "Favorite Planner plans", "Planes favoritos de Planner", "Plannerのお気に入りのプラン一覧"],
  ["recent", "Recently viewed Planner plans", "Planes recientes de Planner", "最近のPlannerプラン一覧"],
  ["activity", "My activity in Planner", "Actividad en Planner", "Plannerの履歴"],
  ["rosterPlans", "My Planner roster plans", "Planes de mis listas de miembros de Planner", "Plannerの参加中の名簿のプラン"],
]) add("tasks.planner.self." + id, names, identity);

const owners = {
  mailbox: ["in my mailbox", "en mi buzón", "メールボックス内の"],
  default: ["in the default calendar", "del calendario predeterminado", "既定の予定表の"],
  named: ["from my secondary calendar", "del calendario secundario", "他の予定表の"],
  grouped: ["in the calendar in my group", "del calendario de mi grupo", "グループ内の予定表の"],
};
for (const [path, authority] of [["calendar.", []], ["calendar.self.", identity]]) {
  const delta = path === "calendar." ? "calendar.delta." : "calendar.selfDelta.";
  add(delta + "calendars", ["Changes to the calendar list", "Cambios en la lista de calendarios", "予定表一覧の差分"], authority);
  for (const [owner, parent] of Object.entries(owners)) {
    const source = parent.map((p, i) => i === 2 ? (authority[i] ?? "") + p : [p, authority[i]].filter(Boolean).join(" "));
    add(delta + owner + "Events", ["Event changes", "Cambios de eventos", "予定の差分"], source);
    if (["default", "named"].includes(owner)) add(delta + (owner === "named" ? "namedView" : "view"),
      ["Calendar changes by date", "Cambios por fecha", "期間内の差分"], source);
    if (owner !== "mailbox" && !authority.length) continue;
    for (const [id, ...phrases] of [
      ["events", "All events", "Todos los eventos", "予定一覧"],
      ["event", "One event", "Un evento", "予定の詳細"],
      ["attachments", "Event attachments", "Adjuntos del evento", "予定の添付ファイル一覧"],
      ["instances", "Occurrences of this event", "Repeticiones del evento", "予定の繰り返し"],
      ["view", "Events by date", "Eventos por fecha", "期間内の予定"],
    ]) {
      if (id === "view" && owner === "mailbox") continue;
      const beta = owner === "default" && id === "view";
      add(path + owner + "." + id, phrases, beta ? source.map((s,i) => s + [" in preview", " en versión preliminar", "プレビュー"][i]) : source);
    }
  }
}
for (const [id, ...phrases] of [
  ["groups", "All calendar groups", "Todos los grupos de calendarios", "予定表グループ一覧"],
  ["group", "One calendar group", "Un grupo de calendarios", "予定表グループの詳細"],
  ["groupCalendars", "Calendars in my group", "Calendarios del grupo", "グループ内の予定表一覧"],
  ["groupCalendar", "A calendar in this group", "Un calendario del grupo", "グループ内の予定表の詳細"],
  ["calendars", "Other calendars I own", "Mis otros calendarios", "他の予定表一覧"],
  ["calendar", "One secondary calendar", "Un calendario secundario", "他の予定表の詳細"],
  ["primary", "My primary calendar", "Mi calendario principal", "既定の予定表の詳細"],
  ["view", "Events by date on the primary calendar", "Eventos por fecha del calendario principal", "既定の予定表の期間内の予定"],
]) add("calendar.self." + id, phrases, identity);

for (const [path, ...authority] of [
  ["me", "in my default drive", "en la unidad predeterminada", "既定のドライブの"],
  ["users", ...identity],
]) {
  for (const [key, ...phrase] of [
    ["item", "File size", "Tamaño de archivo", "ファイルサイズ"],
    ["children", "Folder contents", "Contenido de carpeta", "フォルダの内容"],
    ["versions", "File versions", "Versiones del archivo", "ファイルバージョン一覧"],
    ["version", "Details of this file version", "Una versión de archivo", "選択したファイルバージョンの詳細"],
    ["textRange", "Direct text file bytes", "Bytes del archivo de texto", "テキストファイルのバイト列"],
    ["delta", "File changes", "Cambios de archivos", "ファイルの差分"],
  ]) add("files.owner." + path + "." + key, phrase, authority);
}
for (const [key, ...phrase] of [
  ["folders", "Select a contact folder by name", "Elegir una carpeta de contactos por nombre", "連絡先フォルダを名前で選択"],
  ["folder", "Name of this contact folder", "Nombre de esta carpeta de contactos", "連絡先フォルダの名前"],
  ["contacts", "Modified dates of default contacts", "Fechas de modificación de contactos", "既定の連絡先の更新日時"],
  ["contact", "Work details of this default contact", "Datos laborales del contacto", "既定の連絡先の勤務先"],
  ["photo", "Listed contact photo dimensions", "Dimensiones de foto del contacto de la lista", "更新日時一覧の連絡先の写真サイズ"],
  ["image", "Photo of a listed contact", "Foto de un contacto de la lista", "一覧の連絡先の写真を取得"],
  ["inFolder", "Modification times of contacts in the folder", "Fechas de modificación de contactos de la carpeta", "フォルダ内の連絡先の更新日時"],
  ["roles", "Job titles of contacts from this folder", "Cargos de contactos de esta carpeta", "フォルダの連絡先の役職一覧"],
  ["folderContact", "Work details of this folder contact", "Datos laborales del contacto de esta carpeta", "フォルダ内の連絡先の勤務先"],
  ["folderPhoto", "Dimensions of a listed folder contact photo", "Dimensiones de foto del contacto de la lista de carpeta", "フォルダの一覧の連絡先の写真サイズ"],
  ["folderImage", "Photo of a listed folder contact", "Foto del contacto de la lista de carpeta", "フォルダの一覧の連絡先の写真を取得"],
  ["children", "Select a contact subfolder", "Elegir subcarpeta de contactos", "連絡先サブフォルダを選択"],
  ["childContacts", "Contacts in the subfolder", "Contactos de esta subcarpeta", "サブフォルダの連絡先一覧"],
  ["childContact", "Work details of a subfolder contact", "Datos laborales del contacto de la subcarpeta", "サブフォルダの連絡先の勤務先"],
  ["lists", "Modified dates of distribution lists", "Fechas de modificación de listas de distribución", "配布リストの更新日時"],
  ["list", "Categories of a distribution list", "Categorías de la lista de distribución", "配布リストの分類項目"],
  ["suggestions", "Suggested names and companies", "Empresas y nombres sugeridos", "おすすめの名前と会社"],
  ["folderChanges", "Contact folder changes", "Cambios de carpetas de contactos", "連絡先フォルダの差分"],
  ["changes", "Changes to contacts in this folder", "Cambios de contactos en la carpeta", "フォルダ内の連絡先の差分"],
]) add("people.personal." + key, phrase, identity);

for (const [key, ...phrase] of [
  ["userChat", "Type of my chat", "Tipo de chat", "チャットの種類"],
  ["userChatMembers", "Select a chat participant", "Elegir un participante del chat", "チャット参加者を選択"],
  ["userChatMember", "Roles of the selected chat participant", "Roles del participante de chat", "チャット参加者の役割"],
  ["userMessages", "Select chat messages", "Elegir mensajes del chat", "チャットメッセージを選択"],
  ["userMessage", "Read a selected chat message", "Ver detalles de un mensaje del chat", "選択したチャットメッセージを表示"],
  ["userHosted", "Inline items in a chat message", "Elementos insertados en el chat", "チャットメッセージの埋め込み項目一覧"],
  ["userHostedItem", "Check an inline item in chat", "Un elemento insertado en el chat", "チャットの埋め込み項目の詳細"],
]) add("teams." + key, phrase, identity);

for (const [id, ...phrase] of [
  ["files.owner.users.list", "My business drives", "Mis unidades empresariales", "業務用ドライブ一覧"],
  ["files.owner.drives.metadata", "Metadata of the checked drive", "Metadatos de la unidad verificada", "選択したドライブの情報"],
  ["files.owner.drives.root", "Root of the checked drive", "Raíz de la unidad verificada", "選択したドライブのルート"],
  ["files.owner.drives.version", "One version in the checked drive", "Una versión en la unidad verificada", "選択したドライブのバージョンの詳細"],
  ["files.owner.drives.delta", "Changes in the checked drive", "Cambios de la unidad verificada", "選択したドライブの差分"],
  ["people.profile.sizedPhoto", "My profile photo at size 96x96", "Mi foto de perfil en tamaño específico", "自分のプロフィール写真の指定サイズ"],
  ["people.colleague.sizedPhoto", "Colleague photo at size 96x96", "Foto de colega en tamaño específico", "同僚の写真の指定サイズ"],
  ["people.colleague.image", "Fetch a colleague's profile image", "Imagen de perfil de mi colega", "同僚の写真を取得"],
  ["people.groups.photo", "Dimensions of a group photo", "Dimensiones de la foto del grupo", "グループの写真の寸法"],
  ["people.groups.image", "Fetch this group photo", "Imagen del grupo", "グループの写真を取得"],
  ["people.groups.sizedPhoto", "Group picture at size 96x96", "Foto del grupo en tamaño específico", "グループ写真の指定サイズ"],
  ["people.groups.sizes", "Available group photo sizes", "Tamaños de foto del grupo", "グループ写真のサイズ一覧"],
  ["people.groups.joinedSizes", "Photo sizes of the groups I joined", "Tamaños de foto de mis grupos", "所属グループの写真サイズ一覧"],
  ["people.contacts.folderNames", "Top-level contact folder names", "Nombres de carpetas de contactos de primer nivel", "最上位の連絡先フォルダ名一覧"],
  ["people.contacts.folderName", "Current name of a contact folder", "Nombre actual de la carpeta de contactos", "連絡先フォルダの現在の名前"],
  ["people.contacts.categories", "Categories for contacts in a folder", "Categorías de contactos de una carpeta", "フォルダ内の連絡先の分類項目"],
  ["people.contacts.folderChanges", "Changes to contact folders", "Cambios de carpetas de contactos", "連絡先フォルダの差分"],
  ["people.contacts.changes", "Changes to contacts in a custom folder", "Cambios de contactos en una carpeta", "フォルダの連絡先の差分"],
  ["teams.members.select", "Pick a team member", "Elegir un miembro del equipo", "チームメンバーを選択"],
  ["teams.member", "Roles for one team member", "Roles de un miembro del equipo", "チームメンバーの役割"],
  ["teams.participantTeams", "Teams of a chat participant", "Equipos de un participante en el chat", "チャット参加者の所属チーム"],
  ["teams.participantStatus", "Communications presence of this chat participant", "Presencia del participante del chat en Comunicaciones", "チャット参加者のコミュニケーションプレゼンス"],
  ["teams.channelTags", "All channel mention tags", "Etiquetas del canal", "チャネルタグ一覧"],
  ["teams.channelTag", "One channel tag", "Una etiqueta del canal", "チャネルタグの詳細"],
  ["teams.channelTagMembers", "Members of this channel tag", "Miembros de la etiqueta de canal", "チャネルタグのメンバー一覧"],
  ["teams.channelTagMember", "One member of the channel tag", "Un miembro de la etiqueta de canal", "チャネルタグのメンバーの詳細"],
  ["tasks.planner.rosterPlans", "Plans in a Planner roster", "Planes de una lista de miembros de Planner", "Planner名簿内のプラン一覧"],
  ["tasks.planner.rosterDelta", "Plan changes in a Planner roster", "Cambios de planes de la lista de miembros de Planner", "Planner名簿のプランの差分"],
  ["tasks.planner.byOwner", "Planner plans owned by this team", "Planes de Planner propiedad del equipo", "チーム所有のPlannerプラン"],
  ["tasks.planner.bucketsByPlan", "Planner buckets filtered by plan", "Depósitos de Planner por plan", "Plannerのプラン別バケット"],
  ["tasks.planner.tasksByPlan", "Planner tasks filtered by plan", "Tareas de Planner por plan", "Plannerのプラン別タスク"],
  ["tasks.planner.unifiedByGroup", "Unified Planner plans by group", "Planes unificados de Planner por grupo", "Plannerのグループ別統合プラン"],
  ["tasks.planner.unifiedByPlan", "Unified Planner tasks by plan", "Tareas unificadas de Planner por plan", "Plannerのプラン別統合タスク"],
  ["tasks.planner.planTaskDelta", "Changes in tasks of this Planner plan", "Cambios de tareas del plan de Planner", "Plannerプランのタスクの差分"],
  ["tasks.todo.listDelta", "Changes in To Do lists", "Cambios de listas de To Do", "To Doリストの差分"],
]) add(id, phrase);

const allTasks = new Map([...scopes, ...selectors]);
const { discovery, reads: candidates } = release;
const rights = [...release.rights, ...release.programRights];
const locales = ["en", "es", "ja"];
const notices = ["Wait for administrator approval.", "Espera la aprobación del administrador.", "管理者の承認をお待ちください。"];
async function run(task, locale, id, state) {
  const excluded = new Set(Array.isArray(id) ? id : [id]);
  const grant = {
    rev: "test", rights: rights.filter(r => state === "on" || !excluded.has(r.id)),
    eligible: rights.filter(r => state !== "hidden" || !excluded.has(r.id)).map(r => ({ ...r, status: r.id === id ? state : "on" })),
    recheck() {}, dispatch() { assert.fail("No dispatch expected"); },
  };
  return discovery.discover(grant, { task, locale }, {}).catch(e => {
    assert.equal(e.code, "unavailable");
    return "";
  });
}

test("the direct read grammar covers the reviewed producer families", () => {
  assert.equal(scopes.size, 138);
  const held = [
    "files.owner.users.textDownload", "files.owner.me.textDownload",
    "files.owner.me.search", "files.owner.me.byName", "files.owner.users.search", "files.owner.users.byName",
    "files.owner.me.roles", "files.owner.me.permission", "files.owner.users.roles", "files.owner.users.permission",
    "files.owner.drives.permission",
    "files.owner.drives.accessCounts", "files.owner.drives.allTime", "files.owner.drives.lastSevenDays",
    "files.owner.drives.driveRecorded", "files.owner.drives.driveActivity",
    "files.owner.drives.fileRecorded", "files.owner.drives.fileActivity",
  ];
  assert.equal(selectors.size, 83);
  const direct = reads => new Set(reads.filter(r => directOnly.test(r.right.id) || selectorOnly.test(r.right.id)).map(r => r.right.id));
  assert.deepEqual(direct(evidenceReads), new Set([...allTasks.keys(), ...held]));
  assert.deepEqual(direct(extraReads), new Set(allTasks.keys()));
  assert.deepEqual(direct(candidates), new Set(allTasks.keys()));
});
for (const [id, prompts] of allTasks) {
  test("match only the requested producer and projection for " + id, async () => {
    const { operation } = candidates.find(r => r.right.id === id);
    for (const [i, locale] of locales.entries()) {
      for (const task of [prompts[i], operation.label[locale]]) {
        const active = await run(task, locale, id, "on");
        assert.equal(active.split("\n")[1]?.split("(")[0], id, "on " + task);
        const off = await run(task, locale, id, "off");
        assert.equal(off.split("\n")[1], id + " " + operation.label[locale] + " off", "off " + task);
        assert.doesNotMatch(off, / -> |args |example |intentId|JavaScript/);
        const pending = await run(task, locale, id, "admin-pending");
        assert.equal(pending, ["rev test", id + " " + operation.label[locale] + " admin-pending", notices[i]].join("\n"), task);
        assert.doesNotMatch(await run(task, locale, id, "hidden"), /\w+\.\w+| -> /, "hidden " + task);
      }
    }
  });
}

test("partial authority or conflicting sources cannot select a direct read, a program or a change", async () => {
  for (const [target, ...phrases] of [
    ["tasks.todo.self.lists", "To Do lists for another user using my signed-in ID", "Listas de To Do de otro usuario con el identificador de mi sesión", "サインイン中のIDで他のユーザーのTo Doリスト一覧"],
    ["calendar.self.default.event", "Event in my shared default calendar using my signed-in ID", "Evento de mi calendario predeterminado compartido con el identificador de mi sesión", "サインイン中のIDで共有された既定の予定表の予定の詳細"],
    ["calendar.self.default.view", "Events by date in the default or secondary calendar using my signed-in ID", "Eventos por fecha en el calendario principal o secundario con el identificador de mi sesión", "サインイン中のIDで既定の予定表または他の予定表の期間内の予定"],
    ["files.owner.me.item", "File metadata in the default drive using my signed-in ID", "Nombre del archivo en la unidad predeterminada con el identificador de mi sesión", "サインイン中のIDで既定のドライブのファイル名"],
    ["people.personal.contact", "Work details for a shared contact using my signed-in ID", "Datos laborales del contacto compartido con el identificador de mi sesión", "サインイン中のIDで共有連絡先の勤務先"],
    ["teams.userChatMembers", "Add a chat participant using my signed-in ID", "Agregar un participante al chat con el identificador de mi sesión", "サインイン中のIDでチャット参加者を追加して"],
    ["tasks.planner.self.assigned", "Planner tasks using my signed-in ID", "Tareas de Planner con el identificador de mi sesión", "サインイン中のIDでPlannerのタスク"],
  ]) {
    for (const [i, locale] of locales.entries()) for (const state of ["on", "off", "admin-pending", "hidden"]) {
      const output = await run(phrases[i], locale, target, state);
      assert.doesNotMatch(output, /\w+\.\w+| -> |intentId|JavaScript| off\n|admin-pending/, phrases[i]);
    }
  }
});

test("an otherwise selected direct read never substitutes another producer", async () => {
  for (const [id, prompts] of allTasks) {
    const right = rights.find(r => r.id === id);
    const parents = right.requiresAny?.at(-1);
    if (!parents?.length) continue;
    const output = await run(prompts[0], "en", parents, "hidden");
    assert.doesNotMatch(output, /\w+\.\w+| -> |intentId|JavaScript/, id);
  }
});

test("Communications presence requires an unambiguous chat participant in every grant state", async () => {
  const id = "teams.participantStatus";
  const queries = [
    // Earlier labels did not identify the producer.
    ["Check a participant’s communications presence", "Consultar la presencia de un participante en Comunicaciones", "参加者のコミュニケーションのプレゼンスを確認"],
    ["Communications presence of a meeting participant", "Presencia de un participante de la reunión en Comunicaciones", "会議参加者のコミュニケーションプレゼンス"],
    ["Channel participant presence in Communications", "Presencia del participante del canal en Comunicaciones", "チャネル参加者のコミュニケーションのプレゼンス"],
    ["Communications presence of the participant in the webinar chat", "Presencia en Comunicaciones del participante del chat del seminario web", "ウェビナーのチャット参加者のコミュニケーションプレゼンス"],
    ["Communications presence of a participant named “Chat”", "Presencia del participante «Chat» en Comunicaciones", "「チャット」という参加者のコミュニケーションプレゼンス"],
  ];
  for (const [i, locale] of locales.entries()) {
    for (const tasks of queries) {
      for (const state of ["on", "off", "admin-pending", "hidden"]) {
        const result = await run(tasks[i], locale, id, state);
        assert.equal(result, "", state + " " + tasks[i]);
      }
    }
  }
});

test("ordinary presence reads remain distinct from Communications presence", async () => {
  for (const id of ["teams.presence", "teams.memberPresence"]) {
    const { operation } = candidates.find(r => r.right.id === id);
    for (const locale of locales) {
      const result = await run(operation.label[locale], locale, "teams.participantStatus", "on");
      assert.equal(result.split("\n")[1]?.split("(")[0], id);
      assert.doesNotMatch(result, /teams\.participantStatus/);
    }
  }
});

test("read selectors reject unrelated targets and unsupported projections", async () => {
  for (const [id, ...prompts] of [
    ["people.colleague.emails.select", "Pick a colleague's work email address", "Elegir la dirección de correo laboral del colega", "同僚の勤務先メールアドレスを選択"],
    ["people.colleague.phones.select", "Pick a colleague's business phone number", "Elegir el número de teléfono laboral de un colega", "同僚の勤務先電話番号を選択"],
    ["people.colleague.projects.select", "Pick a colleague's project and skill", "Elegir un proyecto y una aptitud de este colega", "同僚のプロジェクトとスキルを選択"],
    ["people.colleague.languages.select", "Pick a language from my profile and a colleague's profile", "Elegir un idioma de mi perfil y del colega", "自分のプロフィールと同僚の言語を選択"],
    ["sharepoint.columns.siteFormat", "Check the date format of a SharePoint site or list column", "Formato de fecha de columna del sitio o lista de SharePoint", "SharePointサイト列またはリスト列の日付書式"],
    ["files.shared.default.children", "List folders in the default library of this group or site", "Contenido de la carpeta de la biblioteca predeterminada del grupo o sitio", "グループとサイトの既定ライブラリのフォルダー内一覧"],
    ["tasks.planner.bucketOrder", "Planner order in bucket and progress views", "Orden de Planner por depósito y progreso", "Plannerの進捗とバケットの並び順"],
    ["onenote.groups.resource", "Read the PDF attachment on a Microsoft 365 group OneNote page", "Adjunto PDF de la página de OneNote del grupo de Microsoft 365", "Microsoft 365グループのOneNoteページの添付PDF"],
    ["mail.shared.preview", "Preview this delegated calendar", "Vista previa del calendario delegado", "代理アクセス先の予定表のプレビュー"],
    ["people.colleague.skills.select", "Select a colleague's skill using my signed-in ID", "Elegir una aptitud del colega con el identificador de mi sesión", "サインイン中のIDで同僚のスキルを選択"],
    ["mail.attachments.folderDetail", "Download this selected attachment in a mail folder", "Descargar el adjunto seleccionado de la carpeta de correo", "メールフォルダー内で選択した添付をダウンロード"],
  ]) {
    for (const [i, locale] of locales.entries()) for (const state of ["on", "off", "admin-pending", "hidden"]) {
      const result = await run(prompts[i], locale, id, state);
      assert.doesNotMatch(result, /\w+\.\w+| -> |intentId|JavaScript| off\n|admin-pending/, prompts[i]);
    }
  }
});
