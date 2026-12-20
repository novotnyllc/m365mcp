import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { operations } from "@m365mcp/graph/src/catalog.ts";
import { changes as meetingChanges } from "@m365mcp/graph/src/changes/meetings.ts";
import { createWorkloadDiscovery, discoveryOption } from "../../apps/m365/src/discovery.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

// Natural variants distinct from both catalog labels and the retrieval benchmark.
const scopedCases = [
  ["calendar.dismissReminder", "Dismiss this calendar reminder", "Descarta este recordatorio del calendario", "予定表のこのリマインダーを解除して"],
  ["calendar.snoozeReminder", "Snooze my Outlook reminder", "Pospón el recordatorio de Outlook", "予定表のリマインダーを延期して"],
  ["files.xlsx.createInRoot", "Make an Excel workbook at the top of OneDrive", "Crea un libro de Excel en la raíz de OneDrive", "OneDriveの直下にExcelブックを作って"],
  ["mail.copy", "Copy this email to another folder", "Copia el correo a otra carpeta", "このメールを別のフォルダーにコピーして"],
  ["mail.folders.categorize", "Apply a category to this message in the folder", "Aplica una categoría al correo en esta carpeta", "フォルダー内のメールに分類を付けて"],
  ["mail.folders.flag", "Flag the message in this folder", "Marca para seguimiento el correo de esta carpeta", "このフォルダーのメールにフラグを付けて"],
  ["mail.rules.createCategory", "Create a disabled Outlook rule to assign a category", "Crea una regla desactivada de Outlook para asignar una categoría", "Outlookで分類を付ける停止中のルールを作って"],
  ["teams.markUnreadAfter", "Mark Teams chat messages after this one unread", "Marca como no leídos los mensajes del chat de Teams posteriores a este", "Teamsのチャットでこのメッセージより後を未読にして"],
  ["tasks.planner.moveBucket", "Reorder a bucket in Planner", "Reordena un depósito de Planner", "Plannerのバケットの順番を変えて"],
  ["tasks.planner.moveInBucket", "Reorder this Planner task within its bucket", "Reordena la tarea de Planner en su depósito", "Plannerのバケット内でタスクの順番を変えて"],
  ["tasks.planner.moveInProgress", "Reorder a Planner task in its progress column", "Reordena una tarea de Planner en su columna de progreso", "Plannerの進捗列でタスクを並べ替えて"],
  ["tasks.planner.moveUnassigned", "Reorder this unassigned task in Planner", "Reordena la tarea sin asignar de Planner", "Plannerの未割り当てタスクの順番を変えて"],
  ["tasks.planner.checkStep", "Check off a Planner checklist step", "Marca un paso de la lista de Planner", "Plannerのチェック項目をオンにして"],
];
const cases = [
  ...scopedCases,
  ["mail.createReplyAll", "Prepare a reply-all draft to this email", "Guarda una respuesta a todos como borrador de correo", "このメールへの全員返信を下書きにして"],
  ["mail.createForward", "Draft a forward of this email to Sam", "Redacta un borrador para reenviar este mensaje", "メールの転送用の下書きを作って"],
  ["excel.comments.create", "Post a comment on cell J12 in my Excel workbook", "Deja un comentario en la celda C8 de Excel", "ExcelのセルB2にコメントを付けて"],
  ["excel.worksheets.add", "Add a blank tab to this Excel workbook", "Crea una hoja nueva en el libro de Excel", "Excelのブックに新しいシートを追加して"],
  ["files.text.createInRoot", "Make a plain text file at the top of OneDrive", "Crea un fichero de texto en la raíz de OneDrive", "OneDriveの最上位にテキストファイルを作って"],
  ["files.docx.createInRoot", "Create a Word document in my OneDrive root folder", "Prepara un documento Word en la carpeta raíz de OneDrive", "OneDriveのルートフォルダーにWord文書を作成して"],
  ["files.pptx.createInRoot", "Create one PowerPoint slide in the root of my drive", "Crea una diapositiva PowerPoint en la raíz de mi unidad", "ドライブの直下にPowerPointのスライドを作って"],
  ["files.text.replaceInRoot", "Replace a phrase in my top-level OneDrive TXT file", "Sustituye una frase en el TXT de la raíz de OneDrive", "OneDrive直下のテキストファイルで語句を置き換えて"],
  ["files.docx.replaceInRoot", "Replace text in that Word file at the root of my drive", "Reemplaza texto en el DOCX de la raíz de OneDrive", "OneDriveのルートにあるWord文書で文字列を置換して"],
  ["files.pptx.replaceInRoot", "Substitute a word in the PowerPoint presentation in my drive root", "Sustituye el texto en la presentación de la raíz de mi unidad", "ドライブ直下のスライドの文言を差し替えて"],
  ["calendar.named.appointment", "Add a personal appointment to my other calendar", "Crea una cita en mi otro calendario", "別のカレンダーに個人の予定を入れて"],
  ["calendar.named.invite", "Invite Pat to a meeting on my secondary calendar", "Convoca una reunión en mi calendario secundario", "別の予定表で会議を設定して招待して"],
  ["calendar.named.rescheduleAppointment", "Move the appointment on my other calendar to Friday", "Aplaza la cita de mi calendario secundario", "別のカレンダーの個人予定を延期して"],
  ["calendar.named.rescheduleMeeting", "Postpone my meeting on the other calendar", "Cambia la hora de la reunión de mi otro calendario", "別の予定表の会議を翌日にずらして"],
  ["calendar.named.deleteAppointment", "Delete the appointment on my secondary calendar", "Elimina la cita de mi otro calendario", "別のカレンダーの個人予定を削除して"],
  ["calendar.named.accept", "Accept the invitation on my other calendar", "Acepta la invitación en mi calendario secundario", "別の予定表の会議の招待を承諾して"],
  ["calendar.named.tentativelyAccept", "RSVP maybe to the meeting on my other calendar", "Acepta provisionalmente la reunión de mi otro calendario", "別の予定表の会議を仮承諾して"],
  ["calendar.named.decline", "Decline the invite on my other calendar", "Rechaza la invitación de mi calendario secundario", "別のカレンダーの会議を辞退して"],
  ["calendar.named.cancel", "Cancel the meeting I organized on my secondary calendar", "Cancela la reunión que organicé en mi otro calendario", "別のカレンダーで主催する会議を中止して"],
  ["sharepoint.items.create", "Add an item to my SharePoint list", "Crea un elemento en la lista de SharePoint", "SharePointのリストに項目を追加して"],
  ["tasks.planner.addStep", "Add a checklist step to my Planner task", "Añade un paso a esta tarea de Planner", "Plannerのタスクにステップを追加して"],
  ["calendar.appointment", "Block off an hour on my calendar every Tuesday for four weeks", "Reserva una hora en mi calendario sin invitar a nadie", "毎週水曜に自分だけの予定を4回入れて"],
  ["calendar.invite", "Set up a weekly meeting with Nora and invite her", "Convoca una reunión con Ana para el viernes", "毎週の会議を設定して参加者に案内を送って"],
  ["calendar.rescheduleAppointment", "Push my dentist appointment back an hour", "Cambia la fecha de esta cita personal", "個人の予定を来週にずらして"],
  ["calendar.rescheduleMeeting", "Move just this occurrence of our meeting to noon", "Adelanta la reunión que organizo y avisa a todos", "主催する会議の今回分だけを午後に延期したい"],
  ["calendar.deleteAppointment", "Take this personal appointment off my calendar", "Quita esta cita del calendario", "今回の個人予定だけ消して"],
  ["calendar.accept", "RSVP yes to the meeting invite", "Confirma que asistiré a la reunión", "会議の招待に出席で返事して"],
  ["calendar.tentativelyAccept", "Tell the organizer I might attend", "Responde que quizá asista a esta reunión", "会議に仮出席で回答したい"],
  ["calendar.decline", "Turn down the invitation to tomorrow's meeting", "Declina la invitación para mañana", "招待された会議を辞退して"],
  ["calendar.cancel", "Call off the meeting I organized and notify everyone", "Anula la reunión que organicé", "主催の会議を中止して出席者に知らせて"],
  ["mail.rules.disable", "Turn off the selected Outlook rule", "Desactiva esta regla del buzón", "この受信ルールをオフにして"],
  ["mail.folders.create", "Set up an Outlook folder called Orders", "Crea una carpeta de correo para pedidos", "メール用フォルダーを新しく作って"],
  ["mail.folders.createChild", "Add a subfolder to my inbox", "Añade una subcarpeta a la bandeja de entrada", "受信トレイに子フォルダを追加して"],
  ["mail.folders.rename", "Give this inbox folder a different name", "Renombra la carpeta del buzón", "メールのフォルダ名を変えて"],
  ["mail.categories.create", "Make a new category for Outlook", "Agrega una categoría a Outlook", "Outlookで新しい分類を追加して"],
  ["mail.categories.recolor", "Change the color of that mail category", "Modifica el color de la categoría de correo", "メールのカテゴリの色を変更して"],
  ["mail.notes.rename", "Retitle this Outlook note", "Cambia el título de mi nota de Outlook", "Outlookのメモのタイトルを変えて"],
  ["mail.messages.organize", "Put a follow-up flag on this email", "Clasifica el mensaje con una categoría", "このメールのフラグを設定して"],
  ["mail.recall", "Retract the email I sent", "Retira el mensaje enviado", "送信済みのメールを撤回して"],
  ["mail.unsubscribe", "Opt out of this newsletter", "Cancela mi suscripción al boletín", "メルマガの配信を止めたい"],
  ["mail.move", "Move this email into the Orders folder", "Traslada el mensaje a Pedidos", "メールを別のフォルダに移動して"],
  ["mail.createDraft", "Write an email and save it as a draft", "Escribe un correo y guárdalo como borrador", "新規の下書きメールを書いて"],
  ["mail.createReply", "Prepare a reply to this email without sending", "Contesta al mensaje en borrador", "メールに返事の下書きを作って"],
  ["mail.editDraft", "Rewrite the subject on my draft", "Modifica el asunto del borrador", "下書きの件名を修正して"],
  ["mail.send", "Deliver a new email to Jordan", "Manda un mensaje por correo", "新しいメールを送ってほしい"],
  ["onenote.createNotebook", "Start a new notebook for my recipes", "Haz un bloc de notas en OneNote", "OneNoteで新しいノートブックを作って"],
  ["onenote.createSection", "Add a section to my notebook", "Agrega una sección al bloc de OneNote", "このノートブックにセクションを追加して"],
  ["onenote.createSectionGroup", "Make a section group in this notebook", "Crea un grupo de secciones en mi bloc", "OneNoteのノートブックにセクショングループを作って"],
  ["teams.hideChat", "Hide this conversation from my Teams chat list", "Oculta este chat de Teams en mi lista", "Teamsのチャットを一覧から非表示にして"],
  ["teams.unhideChat", "Bring this hidden Teams chat back to my list", "Vuelve a mostrar el chat oculto de Teams", "Teamsのチャットをもう一度表示して"],
  ["onenote.createPage", "Start a fresh page in this notebook section", "Agrega una página en esta sección de OneNote", "OneNoteのセクションに新しいページを作って"],
  ["onenote.appendPage", "Add a paragraph to the existing OneNote page", "Añade un párrafo al final de la página de OneNote", "OneNoteページの末尾に文章を追加して"],
  ["sharepoint.items.rename", "Retitle this SharePoint list row", "Modifica el título de este elemento de SharePoint", "SharePointリストの項目名を変えて"],
  ["tasks.todo.createList", "Make another To Do list", "Añade una lista en To Do", "To Doでリストを作って"],
  ["tasks.todo.renameList", "Change my To Do list's name", "Modifica el nombre de la lista de To Do", "To Doリストの名前を直して"],
  ["tasks.todo.createTask", "Create a To Do task for groceries", "Crea una tarea para comprar pan en To Do", "To Doに買い物タスクを作成して"],
  ["tasks.todo.renameTask", "Retitle the To Do task", "Ponle otro título a la tarea de To Do", "To Doのタスク名を変えたい"],
  ["tasks.todo.completeTask", "Finish my To Do task", "Marca como terminada la tarea en To Do", "To Doのタスクを完了済みにして"],
  ["tasks.todo.deleteTask", "Erase this task in To Do", "Elimina esa tarea en To Do", "To Doのタスクを消して"],
  ["tasks.todo.addStep", "Put another step on this To Do task", "Agrega un paso a la tarea de To Do", "To Doのタスクにステップを追加して"],
  ["tasks.todo.renameStep", "Rename that step on my To Do checklist", "Cambia el título del paso en To Do", "To Doのステップ名を変更して"],
  ["tasks.todo.checkStep", "Uncheck this To Do step", "Marca un paso de la tarea en To Do", "To Doのステップをチェックして"],
  ["tasks.todo.deleteStep", "Discard that To Do step", "Suprime el paso de la tarea en To Do", "To Doのステップを削除して"],
  ["tasks.planner.renamePlan", "Retitle my plan in Planner", "Dale un nuevo nombre al plan en Planner", "Plannerのプラン名を変更して"],
  ["tasks.planner.createTask", "Add a task to this Planner bucket", "Agrega otra tarea al plan de Planner", "Plannerのプランにタスクを作って"],
  ["tasks.planner.createBucket", "Create a bucket for this Planner plan", "Añade un depósito en Planner", "Plannerのプランにバケットを作って"],
  ["tasks.planner.renameBucket", "Rename this bucket on my Planner board", "Cambia el nombre del depósito en Planner", "Plannerのバケットの名前を直して"],
  ["tasks.planner.renameTask", "Change the title of the Planner task", "Renombra mi tarea en Planner", "Plannerタスクのタイトルを変えて"],
  ["tasks.planner.completeTask", "Set my Planner task to done", "Completa esta tarea en Planner", "Plannerタスクを完了にしたい"],
  ["tasks.planner.deleteTask", "Get rid of that Planner task", "Quita esta tarea del plan de Planner", "Plannerからタスクを消して"],
  ["tasks.planner.postComment", "Write a comment on this Planner task", "Publica un comentario sobre la tarea en Planner", "Plannerのタスクにコメントを書いて"],
  ["people.contacts.create", "Create an Outlook contact", "Agrega un contacto a Outlook", "Outlookで連絡先を追加して"],
  ["people.contacts.createInFolder", "Add a contact to my Clients folder", "Crea un contacto en la carpeta Clientes", "顧客フォルダーに連絡先を作って"],
  ["people.contacts.createFolder", "Make a folder for my contacts", "Añade una carpeta de contactos", "連絡先フォルダーを作って"],
  ["people.contacts.createChildFolder", "Add a subfolder under this contact folder", "Crea una subcarpeta de contactos", "連絡先のサブフォルダーを追加して"],
  ["people.contacts.renameFolder", "Rename this contact folder", "Cambia el nombre de la carpeta de contactos", "連絡先フォルダーの名前を変えて"],
  ["people.contacts.update", "Change this contact's display name", "Modifica el nombre de este contacto", "この連絡先の表示名を変更して"],
  ["people.contacts.delete", "Remove this contact from Outlook", "Borra este contacto", "この連絡先を消して"],
  ["teams.postChat", "Send a note to the group chat", "Escribe algo en el chat de Teams", "グループチャットに送って"],
  ["teams.postChannel", "Post an announcement to this channel", "Publica un anuncio en el canal", "チャネルにお知らせを書いて"],
  ["teams.replyChannel", "Answer this channel post", "Responde a la publicación del canal", "チャネルの投稿に返事して"],
  ["teams.quoteChat", "Cite that message in the group chat", "Cita ese mensaje en el chat", "チャットの発言を引用して"],
  ["teams.mentionChat", "Tag someone in the chat", "Etiqueta a Eva en el chat", "チャットでメンションしたい"],
  ["teams.mentionChannel", "Mention Nora in a channel announcement", "Menciona a Eva en una publicación del canal", "チャネル投稿にメンションを付けて"],
  ["teams.mentionReply", "Tag Nora in my reply to that Teams post", "Menciona a Eva en la respuesta del canal", "チャネルの返信でメンションして"],
  ["teams.reactChat", "React with a heart in this chat", "Reacciona al mensaje de chat", "チャットのメッセージにいいねして"],
  ["teams.reactPost", "Give the channel post a thumbs up", "Dale me gusta a esta publicación del canal", "チャネルの投稿にリアクションを付けて"],
  ["teams.reactReply", "React to the reply on this post", "Reacciona a la respuesta del canal", "チャネルの返信に反応して"],
  ["teams.unreactChat", "Remove my emoji reaction in this chat", "Quita la reacción que puse en el chat", "チャットのリアクションを外して"],
  ["teams.unreactPost", "Undo my reaction on the channel post", "Retira mi reacción de esta publicación", "チャネル投稿からいいねを外して"],
  ["teams.unreactReply", "Take my reaction off that Teams reply", "Elimina mi reacción a esa respuesta en Teams", "Teamsの返信からリアクションを削除して"],
  ["teams.forwardChat", "Forward this chat message to a different chat", "Reenvía este mensaje a otro chat", "チャットの発言を別のチャットに転送して"],
  ["teams.forwardPost", "Relay the channel post into a chat", "Reenvía la publicación del canal al chat", "チャネル投稿をチャットに転送して"],
  ["teams.forwardReply", "Forward the reply from the channel thread", "Reenvía la respuesta de Teams a un chat", "チャネルの返信を転送して"],
];

const selection = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
const effects = [...extraChanges.map(c => c.operation), ...operations.filter(op => op.effect !== "read")];
function grant(off, hidden) {
  return {
    rev: "rev", recheck() {}, dispatch() { assert.fail("No workload access during discovery"); },
    rights: selection.rights.filter(r => r.id !== off && r.id !== hidden),
    eligible: selection.rights.filter(r => r.id !== hidden).map(r => ({ ...r, status: r.id === off ? "off" : "on" })),
  };
}

test("change families keep the requested operation and right across languages", async () => {
  const ids = new Set(cases.map(([op]) => op));
  assert.deepEqual(ids, new Set(effects.map(o => o.op)));
  const options = new Set([...operations, ...extraReads.map(c => c.operation), ...extraChanges.map(c => c.operation)].map(o => o.op));
  const misses = [];
  for (const [op, ...prompts] of cases) {
    const right = effects.find(o => o.op === op).right;
    for (const [index, locale] of ["en", "es", "ja"].entries()) {
      for (const state of ["active", "off", "hidden"]) {
        const current = grant(state === "off" ? right : undefined, state === "hidden" ? right : undefined);
        const response = await selection.discovery.discover(current, { task: prompts[index], locale }, {})
          .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
        const first = response.split("\n")[1] ?? "";
        // Hidden changes cannot be replaced by a read, a sibling change or an access prompt.
        const offered = response.split("\n").some(line => options.has(line.split("(")[0]) || / (?:off|pending)$/.test(line));
        if (state === "active" ? !first.startsWith(op + "(") :
          state === "off" ? !(first.startsWith(right + " ") && first.endsWith(" off")) :
            offered) {
          misses.push([locale, op, state, first.split("(")[0].slice(0, 35)]);
        }
      }
    }
  }
  assert.equal(misses.length, 0, JSON.stringify(misses));
});

test("Planner reorder requests cannot offer order reads or a substitute action", async () => {
  const all = grant();
  const off = { ...all, rights: [], eligible: all.eligible.map(r => ({ ...r, status: "off" })) };
  for (const [locale, task] of [
    ["en", "Reorder a bucket in Planner. Never mind."],
    ["es", "Reordena un depósito de Planner. Olvídalo."],
    ["en", "Reorder this Planner task within its bucket and delete it"],
    ["es", "Reordena la tarea de Planner en su depósito y elimina la tarea"],
    ["en", "Reorder this Planner task into a different bucket"],
    ["es", "Reordena esta tarea de Planner en otro depósito"],
    ["en", "Do not reorder a Planner task in its progress column"],
    ["es", "No reordenes una tarea de Planner en su columna de progreso"],
  ]) {
    for (const current of [all, off]) {
      const response = await selection.discovery.discover(current, { task, locale }, {})
        .catch(error => { assert.equal(error.code, "unavailable"); return ""; });
      assert.doesNotMatch(response, /\w+\.\w+|intentId|approvalUrl| (?:off|pending)$/m, task);
    }
  }
});

test("hidden exact change labels cannot substitute a read, another change or unrelated access", async () => {
  for (const [op] of scopedCases) {
    const option = effects.find(o => o.op === op);
    for (const [locale, task] of Object.entries(option.label)) {
      await assert.rejects(selection.discovery.discover(grant(undefined, option.right), { task, locale }, {}),
        { code: "unavailable" }, task);
      const off = await selection.discovery.discover(grant(option.right), { task, locale }, {});
      assert.ok(off.split("\n")[1].startsWith(option.right + " "), task);
      assert.match(off.split("\n")[1], / off$/, task);
    }
  }
});

test("hidden reactions do not redirect to consent for disabled Teams reads", async () => {
  for (const [op, ...prompts] of cases.filter(([id]) => id.startsWith("teams.react"))) {
    const hidden = grant(undefined, effects.find(o => o.op === op).right);
    const current = {
      ...hidden, rights: [],
      eligible: hidden.eligible.map(r => ({ ...r, status: "off" })),
    };
    for (const [index, locale] of ["en", "es", "ja"].entries()) {
      const result = await selection.discovery.discover(current, { task: prompts[index], locale }, {})
        .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
      assert.doesNotMatch(result, / off$|teams\./m, locale + " " + op);
    }
  }
});

test("unsupported scopes, ambiguous targets and questions never trigger proposals or access guidance", async () => {
  const choices = grant();
  const readOnly = { ...choices, rights: choices.rights.filter(r => r.effect === "read"),
    eligible: choices.eligible.map(r => r.effect === "read" ? r : { ...r, status: "off" }) };
  for (const task of [
    "Do not dismiss this calendar reminder", "Pospón el recordatorio del calendario compartido", "予定表のリマインダーを延期しないで",
    "Copy all emails to another folder", "No copies el correo a otra carpeta", "メールを別のフォルダーにコピーしないで",
    "Create an enabled Outlook rule to assign a category", "Crea una regla para asignar una categoría y reenviar el correo",
    "Mark Teams channel messages unread", "No marques como no leídos los mensajes del chat de Teams posteriores a este",
    "Reorder this Planner task across buckets", "No reordenes la tarea sin asignar de Planner", "Plannerの未割り当てタスクを並べ替えないで",
    "Create an Excel workbook at the root of OneDrive with macros", "OneDriveの直下のExcelブックを上書きして",
    "Create a summary of a standalone Teams meeting", "Create a reminder for my calendar appointment",
    "Borra el recordatorio de esta cita en mi calendario", "予定表のイベントのリマインダーを削除して",
    "Create a Teams meeting", "Invite Pat to a standalone online meeting", "Post a standalone Teams meeting link to the chat",
    "Create a recurring standalone online meeting", "Set up a standalone Teams meeting on the shared calendar",
    "Can I create a standalone Teams meeting?", "Delete a standalone online meeting", "Reschedule my standalone Teams meeting",
    "Crea una reunión de Teams con invitados", "Cancela la reunión independiente de Teams",
    "オンライン会議を作って全員を招待して", "単独のTeams会議を延期して", "Teamsの独立した会議を作成できますか？",
    "Add a comment in Excel", "Create a new workbook with a sheet in Excel", "Add a tab to Teams",
    "Comment on cells B2:B9 in Excel", "Add a chart to this worksheet in Excel", "Add a comment on Excel B2 mentioning Lee",
    "Add a button to this Excel cell with a comment", "Add a worksheet and insert a chart into the Excel workbook",
    "Put a Word file at the root of my drive", "Create a shortcut to a Word file in the OneDrive root",
    "Add a button to this Excel worksheet", "Agrega un botón a la hoja de Excel", "Excelのシートにボタンを追加して",
    "Add a column to this Excel worksheet", "Add a worksheet to the shared Excel workbook",
    "Crea una hoja", "Pon un comentario en varias celdas de Excel", "Añade una fila a la hoja de Excel",
    "Excelシートを複製して", "ExcelのA2とB3にコメントを追加して", "共有のExcelブックにシートを追加して",
    "Replace the text file in my drive root", "Create then delete a Word document in my OneDrive root",
    "Reemplaza el archivo de texto en la raíz de mi unidad", "OneDriveのルートでテキストファイルを置換して",
    "Create a Word document in a OneDrive subfolder", "Create a Word document in the root of SharePoint",
    "Move a Word file to my drive root", "Replace the PowerPoint file at the root of my drive",
    "Crea un documento Word en una subcarpeta de OneDrive", "Crea un archivo de texto en la raíz compartida",
    "OneDriveのサブフォルダーにWord文書を作って", "ルートにあるPowerPointを削除して",
    "Show this Teams chat", "Which chats have I hidden?", "¿Puedo ocultar este chat?", "チャットを非表示にできますか？",
    "Turn off all inbox rules", "Enable this mail rule", "Is the Inbox rule disabled?", "Can I turn this rule off?",
    "Desactiva todas las reglas de correo", "¿Está desactivada esta regla de Outlook?", "受信ルールをすべて無効にして",
    "受信ルールが無効か確認したい", "Delete private file", "Delete my personal calendar", "Create a personal document", "Add everyone to my group",
    "Delete my private SharePoint page", "Send this meeting invitation via email",
    "Move this spreadsheet row", "Move all messages into this folder", "Elimina todas las tareas de Planner",
    "Cancel the meeting in a shared calendar", "Crea una cita en el calendario compartido", "共有カレンダーの予定を削除して",
    "Cancel all meetings in this series", "Cancela toda la serie de reuniones", "会議シリーズ全体をキャンセルして",
    "Create a calendar", "Crea otro calendario", "予定表を追加して",
    "Book a daily meeting", "Cancel the meeting without notifying anyone", "Cancel the meeting series",
    "Can I reply no to the meeting invitation?", "Can I RSVP no to this meeting?",
    "Do not reply no to the meeting invitation", "Would like to know who sent this chat",
    "Is my meeting invitation accepted?", "¿Puedo rechazar la invitación?", "会議の招待に返信できますか？",
    "When was this meeting moved?", "Show my draft reply", "Tell me about the Teams chat reactions",
    "Don't send an invitation", "No canceles la reunión", "会議をキャンセルしないで",
  ]) {
    for (const current of [choices, readOnly]) {
      const result = await selection.discovery.discover(current, { task }, {})
        .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
      assert.doesNotMatch(result, /intentId| off\n|reconnect/, task);
    }
  }
});

test("generic terms alone cannot justify requesting access", async () => {
  const current = { ...grant(), rights: [], eligible: selection.rights.map(r => ({ ...r, status: "off" })) };
  for (const task of ["Find a hotel", "Look up a dinosaur", "Busca un restaurante"]) {
    const result = await selection.discovery.discover(current, { task }, {})
      .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
    assert.doesNotMatch(result, / off\n|reconnect/, task);
  }
});

test("numeric requests admit only the recognized function on the current grant", async () => {
  for (const [task, name] of [
    ["NORM.S.INV", "norm_S_Inv"], ["REDONDEAR.MENOS en Microsoft Excel", "roundDown"],
    ["Excelで小数点以下を四捨五入して", "round"], ["Calculate the square root of 144", "sqrt"],
  ]) {
    const op = "excel.functions." + name;
    const run = current => selection.discovery.discover(current, { task }, {});
    assert.ok((await run(grant())).split("\n")[1].startsWith(op + "("), task);
    assert.ok((await run(grant(op))).split("\n")[1].startsWith(op + " "), task);
    await assert.rejects(run(grant(undefined, op)), { code: "unavailable" });
  }
  const spanish = await selection.discovery.discover(grant(), { task: "CORREOS SIN LEER", locale: "es" }, {});
  assert.match(spanish, /mail\.unread\(/);
  assert.doesNotMatch(spanish, /excel\.functions/);
});

test("reply polarity and implicit destinations do not select an unrelated mail operation", async () => {
  for (const [op, ...tasks] of [
    ["calendar.accept", "Reply yes to this invitation", "明日の会議に参加すると伝えて"],
    ["calendar.decline", "Respond no to the meeting invitation", "Contesta que no a la invitación"],
    ["calendar.tentativelyAccept", "会議の招待は仮で受けておいて"],
    ["calendar.invite", "Agéndame una reunión semanal con Carlos"],
    ["mail.move", "メールをフォルダーに入れて", "Put this message into my mail folder"],
    ["mail.messages.status", "Check if I can unsubscribe from this email"],
    ["teams.mentionChannel", "Send a message on a Teams channel mentioning a colleague"],
    ["teams.replyChannel", "Respond to this Teams thread"],
    ["tasks.todo.completeTask", "Mark this task as finished in To Do"],
  ]) {
    for (const task of tasks) {
      const result = await selection.discovery.discover(grant(), { task }, {});
      assert.ok(result.split("\n")[1].startsWith(op + "("), task);
    }
  }
});

test("a missing specific read does not prompt consent to a different disabled right", async () => {
  for (const [hidden, task] of [
    ["teams.chatMembers", "Who's in this Teams chat?"],
    ["mail.messages.status", "Can I unsubscribe from this message?"],
    ["tasks.planner.history", "Show changes to my Planner task"],
    ["people.profile.sizes", "What resolutions are available for my profile picture?"],
  ]) {
    const current = grant(undefined, hidden);
    const result = await selection.discovery.discover({
      ...current, rights: [], eligible: current.eligible.map(r => ({ ...r, status: "off" })),
    }, { task }, {}).catch(e => { assert.equal(e.code, "unavailable"); return ""; });
    assert.doesNotMatch(result, / off\n|reconnect/, task);
  }
});

// Exercise the compiled candidate in isolation. This fixture neither adds
// the right to the registered catalog nor assumes the right is available.
test("standalone creation keeps its own ID and cannot become an invitation", async () => {
  const op = "meetings.online.create";
  const meeting = meetingChanges.find(c => c.operation.op === op);
  const invitation = extraChanges.find(c => c.operation.op === "calendar.invite");
  const calendar = extraReads.find(c => c.operation.op === "calendar.personal.default");
  const { discover } = createWorkloadDiscovery([meeting, invitation, calendar].map(c => discoveryOption(c)));
  for (const [locale, task] of [
    ["en", "Set up a standalone Teams meeting for Thursday"],
    ["es", "Crea una reunión independiente de Teams para el viernes"],
    ["ja", "Teamsで単独のオンライン会議を作って"],
  ]) {
    for (const mode of ["on", "off", "hidden"]) {
      const current = {
        ...grant(),
        rights: [calendar.right, invitation.right, ...(mode === "on" ? [meeting.right] : [])],
        eligible: [{ ...calendar.right, status: "on" }, { ...invitation.right, status: "on" },
          ...(mode === "hidden" ? [] : [{ ...meeting.right, status: mode }])],
      };
      const request = query => discover(current, { ...query, locale }, {});
      assert.ok((await request({ op: invitation.operation.op })).includes(invitation.operation.signature));
      const result = await request({ task }).catch(e => { assert.equal(e.code, "unavailable"); return ""; });
      assert.doesNotMatch(result, /calendar\.invite/);
      if (mode === "on") {
        assert.ok(result.split("\n")[1].startsWith(op + "("));
        assert.ok((await request({ op })).includes(meeting.operation.signature));
        assert.ok((await request({ task: op })).includes(meeting.operation.signature));
      } else {
        assert.doesNotMatch(result, /intentId|approvalUrl/);
        if (mode === "off") assert.ok(result.split("\n")[1].endsWith(" off") && result.includes(op));
        else assert.equal(result, "");
        await assert.rejects(request({ op }), { code: "unavailable" });
      }
    }
  }
});

test("quoted drafts require a current read, disclose exclusions and never substitute delivery", async () => {
  for (const op of ["mail.createReplyAll", "mail.createForward"]) {
    const [, ...tasks] = cases.find(([name]) => name === op);
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      const detail = await selection.discovery.discover(grant(), { op, locale }, {});
      assert.match(detail, /requires .*mail\.read/);
      assert.match(detail, /mail\.list/);
      assert.match(detail, /Bcc|Cco/);
      assert.match(detail, /Save only|Solo se guarda|送信しません/);
      if (op === "mail.createForward") assert.match(detail, /cc .*\[\]/);
      for (const current of [grant("mail.read"), grant(undefined, "mail.read")]) {
        await assert.rejects(selection.discovery.discover(current, { op, locale }, {}), { code: "unavailable" });
        const reply = await selection.discovery.discover(current, { task: tasks[i], locale }, {})
          .catch(error => { assert.equal(error.code, "unavailable"); return ""; });
        assert.doesNotMatch(reply, /mail\.|intentId|approvalUrl/);
      }
    }
  }
  for (const [locale, task] of [
    ["en", "Send a reply to everyone on this email"],
    ["es", "Reenvía este mensaje de correo ahora"],
    ["ja", "このメールを全員に返信して送信して"],
    ["en", "Draft a reply-all with Bcc for my email"],
    ["es", "Prepara un borrador de reenvío con copia a Marta"],
    ["ja", "添付ファイル付きの転送の下書きを作成して"],
    ["en", "Draft a reply to all employees from this email"],
    ["es", "Prepara un borrador de respuesta a todos los empleados"],
    ["ja", "全社員に全員返信の下書きを作成して"],
    ["en", "Draft a reply to all emails in the inbox"],
    ["es", "Prepara una respuesta a todos los correos como borrador"],
    ["ja", "全員返信の下書きを作成しないで"],
  ]) {
    const reply = await selection.discovery.discover(grant(), { task, locale }, {})
      .catch(error => { assert.equal(error.code, "unavailable"); return ""; });
    assert.doesNotMatch(reply, /intentId|approvalUrl| off\n/, task);
  }
});

test("a withdrawal, condition or second directive takes priority over each action family", async () => {
  const all = grant();
  const disabled = { ...all, rights: [], eligible: all.eligible.map(r => ({ ...r, status: "off" })) };
  const reads = all.rights.filter(r => r.effect === "read");
  const hidden = { ...all, rights: reads, eligible: reads.map(r => ({ ...r, status: "on" })) };
  const wrappers = [
    [x => "Forget my request to " + x, x => "Olvida mi petición de " + x, x => x + "という依頼を撤回して"],
    [x => x + " if the team agrees", x => "Si el equipo acepta, " + x, x => "許可があったら" + x],
    [x => "Search across sources and " + x, x => "Busca en varias fuentes y " + x, x => "情報源を横断検索して" + x],
    [x => x + " and search across sources", x => x + " y busca en varias fuentes", x => x + "から情報源を横断検索して"],
    [x => x + ", but leave it unchanged", x => x + ", pero déjalo como está", x => x + "。やっぱりそのままにして"],
    [x => x + ". Not yet.", x => x + ". Ahora no, espera.", x => x + "。まだ実行しないで"],
    [x => "The message says “" + x + "”", x => "El mensaje dice «" + x + "»", x => "「" + x + "」と書いてある"],
  ];
  for (const phrases of [
    ["archive this email", "archiva este correo", "メールをアーカイブして"],
    ["flag this email", "marca este correo para seguimiento", "このメールにフラグを付けて"],
    ["share this file", "comparte este archivo", "このファイルを共有して"],
    ["complete this Planner task", "completa la tarea de Planner", "Plannerタスクを完了して"],
    ["hide this Teams chat", "oculta el chat de Teams", "Teamsチャットを非表示にして"],
    ["rename my Outlook folder", "renombra la carpeta de Outlook", "Outlookのフォルダー名を変えて"],
    ["react to this Teams post", "reacciona a esta publicación de Teams", "Teamsの投稿にリアクションして"],
    ["assign a category to the email", "asigna una categoría al correo", "このメールに分類を適用して"],
    ["apply a category to the email", "aplica una categoría al correo", "メールに分類を付けて"],
    ["copy this email to a folder", "copia el correo a una carpeta", "メールをフォルダーにコピーして"],
    ["dismiss the Outlook reminder", "descarta el recordatorio del calendario", "予定表のリマインダーを解除して"],
    ["snooze my calendar reminder", "pospón el recordatorio del calendario", "予定表のリマインダーをスヌーズして"],
    ["delete this Outlook contact", "elimina el contacto de Outlook", "Outlookの連絡先を削除して"],
    ["rename a SharePoint list item", "renombra el elemento de SharePoint", "SharePointの項目名を変えて"],
  ]) for (const wrap of wrappers) for (const [i, locale] of ["en", "es", "ja"].entries()) {
    const task = wrap[i](phrases[i]);
    for (const current of [all, disabled, hidden]) {
      const response = await selection.discovery.discover(current, { task, locale }, {})
        .catch(error => { assert.equal(error.code, "unavailable"); return ""; });
      assert.doesNotMatch(response, /\w+\.\w+|intentId|approvalUrl| (?:off|pending)$/m, task);
    }
  }
});
