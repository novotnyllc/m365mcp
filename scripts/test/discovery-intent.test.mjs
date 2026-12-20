import assert from "node:assert/strict";
import test from "node:test";
import { extraReads, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";
import { intentReport } from "./discovery-intent.mjs";

test("natural tasks retrieve the intended capability without crossing effect or grant boundaries", async () => {
  const report = await intentReport();
  for (const [locale, stats] of Object.entries(report)) {
    assert.equal(stats.total, 49);
    assert.deepEqual(stats.misses, [], locale);
    assert.deepEqual(stats.offMisses, [], locale);
    assert.deepEqual(stats.wrongEffect, [], locale);
    assert.deepEqual(stats.wrongAdvice, [], locale);
  }
});

test("unsupported, hidden, ambiguous and historical actions never suggest a neighboring change", async () => {
  const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const selected = rights.filter(right => right.id !== "tasks.todo.deleteTask" && right.id !== "tasks.planner.createTask");
  const grant = { rights: selected, eligible: selected.map(r => ({ ...r, status: "on" })), rev: "rev", recheck() {} };
  for (const task of ["Delete my calendar", "Borra mi calendario", "予定表を削除して",
    "Rename a OneDrive folder", "Renombra la carpeta de OneDrive", "OneDriveのフォルダ名を変更して", "Elimina una tarea de To Do",
    "Delete a To Do task", "To Doのタスクを削除して", "Create a Planner task", "Move a contact"]) {
    await assert.rejects(discovery.discover(grant, { task }, {}), { code: "unavailable" }, task);
  }
  for (const task of ["I would like to see my Teams chat history", "Please tell me who reacted to a Teams post",
    "Please tell me who put a reaction on the channel post", "Quiero ver quién puso una reacción en este chat",
    "Teamsの投稿に誰がリアクションしたか知りたい", "What did he send in the chat?", "Do not send mail", "¿Quién cambió mi tarea de Planner?",
    "チャネルに投稿したメッセージを確認したい", "Show the previous reply to the channel post"]) {
    const result = await discovery.discover(grant, { task }, {});
    assert.doesNotMatch(result, /intentId|reconnect|proposal/, task);
  }
  assert.match(await discovery.discover(grant, { task: "Complete the task" }, {}), /Clarify/);
});

test("selected task creation distinguishes a destination from the object being created", async () => {
  const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const grant = { rights, eligible: rights.map(r => ({ ...r, status: "on" })), rev: "rev", recheck() {} };
  for (const [op, ...tasks] of [
    ["tasks.planner.createTask", "Create a Planner task", "Crea una tarea en este depósito de Planner", "Plannerのバケットにタスクを作成して"],
    ["tasks.planner.createBucket", "Add a Planner bucket for tasks", "Crea un depósito en el plan de Planner", "Plannerのプランにバケットを追加して"],
    ["tasks.todo.createList", "Create a list of tasks in To Do", "Crea una lista de tareas en To Do", "To Doでタスクリストを作成して"],
  ]) {
    for (const task of tasks) {
      const result = await discovery.discover(grant, { task }, {});
      assert.ok(result.split("\n")[1].startsWith(op + "("), task);
    }
  }
});

// Test conversational modifiers independently of the fixed single-action corpus.
const modifiers = [
  ["mail.createDraft", "Put together an email to my manager without sending it", "Prepara un correo para mi jefa sin enviarlo", "上司へのメールを送信せず下書きにして"],
  ["mail.createReply", "Write back to the sender but don't send yet", "Redacta una respuesta sin enviarla", "まだ送らずに返信案を作って"],
  ["mail.editDraft", "Make the existing draft shorter, don't send", "Mejora el borrador sin mandarlo", "下書きの文章を短く直して、送信しないで"],
  ["mail.unsubscribe", "Stop this mailing list subscription", "Dame de baja de este boletín", "このニュースレターの購読をやめて"],
  ["mail.messages.status", "Does this message support unsubscribing?", "¿Puedo cancelar la suscripción de este correo?", "このメールは配信停止できますか"],
  ["mail.messages.organize", "Flag the email for follow-up", "Pon una marca de seguimiento al correo", "メールにフォローアップのフラグを付けたい"],
  ["mail.move", "File the selected email under Projects", "Pasa el correo seleccionado a otra carpeta", "選択したメールを別のフォルダに移して"],
  ["mail.folders.get", "How many unread items are in this mail folder?", "¿Cuántos mensajes sin leer quedan en esta carpeta?", "このフォルダの未読メール件数は？"],
  ["calendar.personal.namedEvent", "Show the location of this appointment on my secondary calendar", "¿Dónde es esta cita de mi otro calendario?", "別の予定表のこの予定の場所を教えて"],
  ["calendar.personal.view", "Check my Outlook schedule from Tuesday to Friday", "Mira mi agenda de Outlook de martes a viernes", "火曜から金曜のOutlookの予定を確認したい"],
  ["calendar.work.recurrences", "When am I usually working remotely?", "¿Qué días trabajo desde casa?", "普段の在宅勤務の曜日は？"],
  ["meetings.attendance.reports", "List all attendance reports from this Teams meeting", "¿Cuáles son los informes de asistencia de esta reunión de Teams?", "Teams会議の出席レポートを一覧で"],
  ["meetings.attendance.report", "Get the total headcount on this attendance report", "Dime el total de asistentes de este informe", "この出席レポートの合計人数は？"],
  ["meetings.transcripts.content", "Who said what during the Teams call?", "¿Quién dijo qué durante la reunión de Teams?", "Teams会議で誰が何を話したか見たい"],
  ["meetings.recordings.get", "Check the metadata for that Teams recording", "Consulta los datos de esta grabación de Teams", "Teamsのこの録画の詳細を確認"],
  ["people.reporting.directReports", "Who reports directly to me?", "¿Qué personas están a mi cargo?", "私の直属の部下は誰？"],
  ["people.directory.lookup", "Find a coworker from their email address", "Localiza a una compañera por su correo electrónico", "メールアドレスから社内の人を探したい"],
  ["people.contacts.image", "Show this contact's picture", "Enséñame la foto de este contacto", "この連絡先の顔写真を表示して"],
  ["people.profile.sizes", "What resolutions are available for my profile picture?", "¿En qué tamaños está mi foto de perfil?", "プロフィール写真で利用できるサイズは？"],
  ["onenote.notebookGroups", "Which section groups are in this OneNote notebook?", "¿Qué grupos de secciones incluye este bloc de OneNote?", "このOneNoteノートブックにあるセクショングループは？"],
  ["tasks.todo.checkStep", "Untick this checklist entry on my To Do task", "Desmarca este elemento de la lista de comprobación de To Do", "To Doタスクのステップのチェックを外して"],
  ["tasks.planner.renameTask", "Give the Planner task a different title", "Ponle otro título a esta tarea de Planner", "Plannerのタスク名を変えたい"],
  ["tasks.planner.postComment", "Add a comment to the selected Planner card", "Escribe un comentario en la tarjeta seleccionada de Planner", "選択したPlannerタスクにコメントを追加したい"],
  ["teams.reactReply", "Like the reply under this Teams post", "Dale me gusta a la respuesta en Teams", "Teamsの返信にいいねを付けたい"],
  ["teams.postChat", "Drop a message in the Teams group chat", "Manda un mensaje por el chat grupal de Teams", "Teamsのグループチャットにメッセージを書いて"],
  ["teams.replyChannel", "Respond in the thread under this Teams post", "Contesta en el hilo de esta publicación de Teams", "Teamsの投稿に返信して"],
  ["teams.chatMembers", "Who's in this Teams group chat?", "¿Quién forma parte de este chat de Teams?", "このTeamsチャットには誰がいる？"],
];

test("negation, current-state inquiries, containing resources and selected objects", async () => {
  const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const misses = [];
  for (const [index, locale] of ["en", "es", "ja"].entries()) {
    for (const row of modifiers) {
      const op = row[0];
      const right = op;
      for (const inactive of [false, true]) {
        const grant = { rev: "rev", recheck() {}, rights: rights.filter(r => !inactive || r.id !== right),
          eligible: rights.map(r => ({ ...r, status: inactive && r.id === right ? "off" : "on" })) };
        const result = await discovery.discover(grant, { task: row[index + 1], locale }, {})
          .catch(error => { assert.equal(error.code, "unavailable"); return ""; });
        const first = result.split("\n")[1] ?? "";
        if (inactive ? !(first.startsWith(right + " ") && first.endsWith(" off")) : !result.includes("\n" + op + "(")) {
          misses.push([locale, op, inactive ? "off" : "on", first.split("(")[0].slice(0, 35)]);
        }
      }
    }
  }
  assert.equal(misses.length, 0, JSON.stringify(misses));
});
