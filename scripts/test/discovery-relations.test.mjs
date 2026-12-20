import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";
import { operations } from "@m365mcp/graph/src/catalog.ts";

// Contrast similar language for state inspection and mutation, and for
// relationships in both directions. No prompt is generated from a contract.
const relations = [
  ["teams.chatViews", "Show my Teams chats again with their visibility", "Lista los chats ocultos en Teams", "Teamsの非表示のチャットを一覧にして"],
  ["meetings.recordings.list", "Show the meeting recording list", "Pásame el listado de grabaciones de la reunión", "会議の録画リストを見せて"],
  ["tasks.todo.checklist", "Check the steps of this To Do task", "¿Incluye un paso la tarea de To Do?", "To Doタスクのチェックリストを表示して"],
  ["calendar.rescheduleMeeting", "Postpone my meeting until Monday", "Mueve la reunión al lunes", "会議を月曜日に延期して"],
  ["mail.shared.messages", "Find new mail that arrived in our shared inbox", "¿Qué mensajes recientes hay en el buzón compartido?", "共有メールボックスに届いたメールを一覧にして"],
  ["mail.search", "Which emails mention the policy?", "¿En qué mensajes se habla de la feria por correo?", "契約を含むメールを検索して"],
  ["calendar.groups.events", "Show the events on the photo group calendar", "Lista los eventos del calendario del grupo de fotografía", "画像研究会のグループ予定表のイベントを一覧にして"],
  ["people.profile.certifications", "Show certifications on my profile", "Muestra las certificaciones de mi perfil", "プロフィールの認定資格を見せて"],
  ["meetings.webinars.attendanceReports", "Show me webinar attendance reports", "Lista los informes de asistencia del seminario web", "ウェビナーの出席レポートを見せて"],
  ["meetings.townhalls.organizer", "Show the town halls I organize", "Lista las asambleas que organizo", "自分が開催するタウンホールを一覧で見せて"],
  ["sharepoint.sites.search", "Find SharePoint sites for product launches", "Encuentra el sitio de SharePoint del taller", "企画のSharePointサイトを検索して"],
  ["mail.createDraft", "Get a message ready for Pat but leave it in Drafts", "Déjame listo un correo para Ana sin mandarlo todavía", "田中さん宛てのメールの下書きを用意して"],
  ["mail.editDraft", "Polish the message I left in Drafts", "Reescribe el texto del borrador anterior", "保存してある下書きの文面を整えて"],
  ["mail.createReply", "Draft an answer to the message I just got", "Deja lista la respuesta a este mensaje", "このメールの返答案を用意して"],
  ["mail.move", "Refile this email into Archive", "Lleva este correo a la carpeta Archivo", "このメールをアーカイブへ移動したい"],
  ["mail.folders.createChild", "Make a folder inside my inbox", "Abre una carpeta nueva dentro de la bandeja de entrada", "受信トレイの中に新しいフォルダーを作って"],
  ["mail.messages.organize", "Unflag that mail", "Desmarca ese correo para que deje de tener seguimiento", "このメッセージのフラグを解除して"],
  ["mail.unsubscribe", "Cancel future deliveries of this newsletter", "Anula la suscripción de este mensaje", "この差出人からのメールは配信解除して"],
  ["mail.recall", "Try to undo the email I already sent", "Intenta deshacer el envío de este correo", "さっき送ったメールを取り戻したい"],
  ["calendar.appointment", "Put time on my calendar for a solo work session", "Bloquea una hora de mi agenda para trabajar a solas", "自分の予定表に作業時間を確保して"],
  ["calendar.invite", "Arrange a meeting and send the invites", "Organiza una reunión e invita al equipo", "会議を開いて参加者を招待して"],
  ["calendar.rescheduleMeeting", "Shift the next instance of my weekly meeting to Friday", "Cambia solo la hora de la próxima reunión que organicé", "定例会議の次の回だけ時刻を変更して"],
  ["calendar.tentativelyAccept", "Reply maybe to my calendar invitation", "Marca como provisional mi asistencia a la reunión", "会議の招待を仮で承諾して"],
  ["calendar.decline", "Say no to this meeting invitation", "Di que no a esta invitación de calendario", "招待に欠席と返答して"],
  ["tasks.todo.completeTask", "Tick off this To Do task", "Da por hecha la tarea de To Do", "To Doのタスクを完了扱いにして"],
  ["tasks.todo.renameTask", "Call the To Do task Packing instead", "Ponle a esta tarea de To Do el nombre Equipaje", "To Doのタスク名を荷造りにして"],
  ["tasks.planner.completeTask", "Mark this Planner task 100 percent complete", "Marca la tarea de Planner como finalizada", "Plannerでタスクを完了に変更して"],
  ["tasks.planner.postComment", "Leave a note in the comments of my Planner task", "Añade un comentario en la tarea seleccionada de Planner", "Plannerの作業にコメントを入れて"],
  ["teams.mentionReply", "Reply in the channel and tag Alex", "Responde a la publicación y etiqueta a Juan", "チャネルの投稿にメンション付きで返信して"],
  ["teams.forwardPost", "Pass this Teams channel post along to a chat", "Comparte esta publicación del canal en otro chat", "チャネルの投稿を他のチャットに転送して"],
  ["teams.unreactPost", "Remove my thumbs up from the Teams channel post", "Quita el me gusta de la publicación del canal", "チャネル投稿へのいいねを解除して"],
  ["files.drive.root.search", "Search my OneDrive for files named report", "Encuentra archivos en mi unidad de OneDrive", "OneDriveでファイル名を検索して"],
  ["onenote.sharedText", "Read the body of a page in a shared notebook", "Lee el texto de una página del bloc compartido", "共有ノートブックのページの本文を読んで"],
  ["mail.attachments.get", "When did this email attachment last change?", "¿Cuál es la fecha de modificación de este adjunto del mensaje?", "このメールの添付ファイルの更新日時は？"],
  ["mail.folders.operation", "Is this folder operation finished in Outlook?", "¿En qué estado está esta operación de carpeta de correo?", "メールフォルダーのこの操作は完了した？"],
  ["mail.folders.messages", "Get the message subjects in the mail folder", "Muestra los asuntos de los correos de la carpeta", "このフォルダ内のメールの件名を並べて"],
  ["mail.rules.get", "Is this rule switched on in Outlook?", "¿Esta regla de correo está activa?", "この受信ルールは有効ですか？"],
  ["mail.rules.disable", "Deactivate the Outlook inbox rule for now", "Apaga la regla seleccionada de Outlook", "この受信トレイルールを無効にして"],
  ["mail.settings.locale", "Which date format is set for my inbox?", "¿Qué zona horaria usa mi buzón?", "受信メールでのタイムゾーンを確認したい"],
  ["calendar.personal.namedInstances", "Which dates belong to this repeating event on my other calendar?", "¿Qué días se repite la cita de mi calendario secundario?", "別のカレンダーの定期予定の各回を確認したい"],
  ["calendar.personal.namedEvent", "Read the reminder for this event on my other calendar", "Mira el recordatorio de esta cita del calendario secundario", "別のカレンダーの予定の通知設定は？"],
  ["tasks.todo.reference", "Which URL does this To Do reference point to?", "¿Qué dirección tiene este enlace de To Do?", "このTo Do参照のリンク先は？"],
  ["tasks.planner.assignedDelta", "Which Planner assignments have changed since last time?", "¿Qué asignaciones de Planner cambiaron desde la última vez?", "前回からのPlanner担当タスクの差分は？"],
  ["teams.channelMembers", "Who was directly added to the Teams channel?", "¿Quién pertenece directamente al canal de Teams?", "Teamsチャネルの直接メンバーは誰？"],
  ["teams.allChannelMembers", "Who can see this channel through another team?", "¿Qué personas acceden al canal a través de otro equipo?", "他のチーム経由でチャネルに参加している人を知りたい"],
  ["mail.messages.status", "Check whether this email is still a draft", "Averigua si el correo sigue siendo un borrador", "メールがまだ下書きかどうか調べたい"],
  ["mail.messages.status", "Is there a way to opt out of this mailing?", "¿Tiene este mensaje la opción de darme de baja?", "このメールには購読解除の機能がある？"],
  ["mail.unsubscribe", "Get me off this mailing list", "Deja de recibir estos correos de la lista", "このメールの配信を停止してほしい"],
  ["mail.messages.targets", "Which flags and labels are on my messages?", "¿Qué etiquetas y marcas tienen mis mensajes?", "メールにどのフラグと分類が付いている？"],
  ["mail.messages.organize", "Clear the follow-up flag from this message", "Quita la marca de seguimiento del correo", "このメールのフラグを外して"],
  ["mail.messages.organize", "Assign this email to the Travel category", "Asigna la categoría Viajes al correo", "このメールに旅行のカテゴリを付けて"],
  ["mail.categories.recolor", "Give the Travel category a different colour", "Pon otro color a la categoría Viajes", "旅行の分類を別の色にして"],
  ["mail.createDraft", "Save a new message for later, without sending", "Guarda un mensaje nuevo para más tarde sin enviarlo", "送らないで新しいメールを下書き保存して"],
  ["mail.createReply", "Leave an unsent answer to their last email", "Guarda mi contestación al correo como borrador", "このメールに対する返信を下書きとして保存して"],
  ["mail.editDraft", "Add a line to the existing email draft", "Añade una frase al borrador que ya tengo", "作成済みの下書きに一文を書き足して"],
  ["mail.move", "Put the selected message under Receipts", "Coloca este mensaje en la carpeta Recibos", "選んだメールを領収書に移して"],
  ["mail.recall", "Undo sending this email", "Solicita la retirada de este correo enviado", "メールの送信を取り消したい"],
  ["mail.children", "Which mail folders are nested inside this one?", "¿Qué carpetas hay dentro de esta carpeta de correo?", "このメールフォルダー直下のフォルダーは？"],
  ["mail.folderMessages", "What mail is inside this folder?", "¿Qué correos contiene la carpeta?", "このフォルダの中のメールを一覧にして"],
  ["people.reporting.directReports", "Who works under me?", "¿Quiénes me reportan directamente?", "自分の配下の社員は？"],
  ["people.reporting.manager", "Who supervises me?", "¿A quién le rindo cuentas?", "私の直属の上長は？"],
  ["people.directory.lookup", "Identify the employee behind this address", "Identifica a la persona de la empresa por su dirección de correo", "このアドレスで組織のユーザーを検索して"],
  ["people.contacts.childFolders", "List folders underneath this contact folder", "¿Qué carpetas cuelgan de esta carpeta de contactos?", "連絡先フォルダーの直下にあるフォルダーを見せて"],
  ["people.contacts.folderContact", "Find the phone for the person in this contact folder", "Mira el teléfono del contacto de esta carpeta", "このフォルダーの連絡先の電話番号を知りたい"],
  ["onenote.childGroups", "Which section groups are inside this OneNote group?", "¿Qué grupos hay dentro de este grupo de secciones de OneNote?", "OneNoteのセクショングループの中のグループを教えて"],
  ["onenote.groupSections", "Which sections does this OneNote group contain?", "¿Qué secciones contiene este grupo de OneNote?", "OneNoteのグループ配下のセクションは？"],
  ["onenote.notebookGroups", "Show the section groups at the top level of my notebook", "Enséñame los grupos de secciones del bloc", "ノートブック直下のセクショングループを見せて"],
  ["onenote.text", "Read what is written on the OneNote page", "Lee lo que pone en esta página de OneNote", "OneNoteのページに何が書かれている？"],
  ["tasks.todo.step", "Check whether the selected To Do step is ticked", "Comprueba si este paso de To Do está marcado", "このTo Doステップがチェック済みか確認して"],
  ["tasks.todo.checkStep", "Mark the checklist item as done in To Do", "Da por completado el paso de To Do", "To Doのチェックリスト項目を完了にして"],
  ["tasks.todo.task", "Is my To Do task already finished?", "¿Ya se completó mi tarea de To Do?", "To Doのタスクは完了している？"],
  ["tasks.todo.completeTask", "Cross the task off my To Do list", "Tacha la tarea de mi lista de To Do", "To Doタスクを済みにして"],
  ["tasks.planner.history", "Show edits to this Planner card", "¿Qué se modificó en la tarjeta de Planner?", "Plannerのカードの変更履歴を見たい"],
  ["tasks.planner.renameTask", "Replace the name on this Planner card", "Cambia el nombre de la tarjeta de Planner", "Plannerのカード名を変更して"],
  ["tasks.planner.postComment", "Comment on this Planner card", "Comenta la tarea en Planner", "Plannerのタスクにコメントを残して"],
  ["teams.replies", "Show the answers to this channel thread", "¿Qué contestaciones hubo en el hilo del canal?", "チャネルの投稿にどんな返事があった？"],
  ["teams.mentionReply", "Mention Pat when replying to this Teams thread", "Al responder al hilo de Teams menciona a Pat", "Teamsのスレッドに返事するときにメンションして"],
  ["teams.unreactReply", "Take back my like on a reply in Teams", "Retira el me gusta de la respuesta en Teams", "Teamsの返信のいいねを取り消したい"],
];

test("direction of relationships and reading state versus changing it", async () => {
  const catalog = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const actions = [...operations, ...[...extraReads, ...extraChanges].map(c => c.operation)];
  const misses = [];
  for (const [expected, ...tasks] of relations) {
    const action = actions.find(o => o.op === expected);
    assert.ok(action, expected);
    for (const [index, locale] of ["en", "es", "ja"].entries()) {
      for (const state of ["on", "off"]) {
        const grant = {
          rights: catalog.rights.filter(r => state === "on" || r.id !== action.right), rev: "x", recheck() {},
          eligible: catalog.rights.map(r => ({ ...r, status: r.id === action.right ? state : "on" })),
        };
        const result = await catalog.discovery.discover(grant, { task: tasks[index], locale }, {})
          .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
        const first = result.split("\n")[1] ?? "";
        if (state === "on" ? !first.startsWith(expected + "(") : !(first.startsWith(action.right + " ") && first.endsWith(" off"))) {
          misses.push([locale, expected, state, first.split("(")[0].slice(0, 30)]);
        }
      }
    }
  }
  assert.equal(misses.length, 0, JSON.stringify(misses));
});

test("an unsupported child operation cannot be replaced with a parent or a sibling change", async () => {
  const catalog = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  for (const task of [
    "Save my Teams chat for later", "Guarda una conversación de Teams", "Teamsのチャットを保存して",
    "Create a Teams channel", "Crea un chat de Teams", "Teamsのチャットを作成して",
    "Remove my meeting recording", "Borra la grabación de la reunión", "会議の録画を削除して",
    "Book a hotel room for two hours", "Resérvame una mesa durante dos horas", "会議室を2時間確保して",
    "Show who will attend my meeting", "¿Quién asistirá a la reunión?", "会議の参加者を教えて",
    "Is the meeting invite accepted?", "¿Puedo aceptar esta convocatoria?", "この招待は承諾済みですか？",
    "Send an existing meeting invitation by email", "Envía la convocatoria por correo", "既存の会議招待をメールで送信して",
    "Read this OneNote page out loud", "Lee en voz alta la página de OneNote", "OneNoteに書いてある内容を読んでください",
    "Identify the author of this Teams post", "¿Quién escribió la publicación del canal?", "Teamsの投稿者を教えて",
    "My meeting schedule", "Attending a meeting", "My calendar invitation", "Review the attendees for this meeting",
    "Make a list of available categories", "The mail is ready", "The task is ready for review",
    "Make a list of days on which we have a meeting", "Add a contact to my email group",
    "Create a OneNote folder", "Añade una carpeta en OneNote", "OneNoteのフォルダを追加して",
    "Add a reminder to my To Do task", "Add an attachment to my Planner task", "Create an Outlook contact group",
    "Delete this contact folder", "Edit this contact’s phone number", "Delete all my contacts",
    "Add a phone to my contact", "Borra el correo del contacto", "連絡先の電話番号を追加して",
    "Set up a new Outlook inbox rule", "Add a forwarding rule to my mail", "Create a calendar in Outlook",
    "Email this draft", "Hide a message in my chat", "Send a reaction by email", "Add a new OneNote note to my existing notebook",
    "Set a due date on my Planner task", "Disable this Outlook account", "Delete a mailbox rule",
  ]) {
    for (const state of ["on", "off"]) {
      const grant = {
        rights: catalog.rights.filter(r => state === "on" || r.effect === "read"), rev: "x", recheck() {},
        eligible: catalog.rights.map(r => ({ ...r, status: r.effect === "read" ? "on" : state })),
      };
      const result = await catalog.discovery.discover(grant, { task }, {}).catch(e => {
        assert.equal(e.code, "unavailable");
        return "";
      });
      assert.doesNotMatch(result, /intentId| off\n|reconnect/, task);
    }
  }
});
