import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { operations } from "@m365mcp/graph/src/catalog.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

// Independently worded requests. Each pair changes either the role of a
// resource, the requested property or whether to inspect or alter its state.
const pairs = [
  ["files.drive.item.get", "How much space does that OneDrive file use?", "Dime el tamaño de ese archivo en OneDrive", "選んだOneDriveファイルの容量を表示して"],
  ["files.drive.item.versions.list", "Check the OneDrive file version history", "Quiero ver las versiones de un archivo de OneDrive", "OneDriveファイルのバージョン履歴を調べて"],
  ["files.drive.item.children.list", "List everything inside this OneDrive folder", "¿Qué hay dentro de esta carpeta de OneDrive?", "OneDriveのフォルダの中身を調べて"],
  ["files.drive.root.search", "Search for a OneDrive file by name", "Localiza el archivo en OneDrive", "OneDriveでファイルを探して"],
  ["files.document.docx", "Get text from a DOCX document in OneDrive", "Ver el texto de un documento docx en OneDrive", "OneDriveのdocxファイルの本文を読んで"],
  ["teams.presence", "How does my availability appear in Teams?", "¿Qué estado tengo en Teams ahora?", "今のTeamsのプレゼンスを表示して"],
  ["teams.primaryChannel", "Find my team's main channel", "Dime cuál es el canal predeterminado de Teams", "Teamsで既定のチャネルを教えて"],
  ["teams.channels", "List channels for that team", "¿Qué canales tiene ese equipo de Teams?", "Teamsのこのチームのチャネルを表示して"],
  ["teams.chatMembers", "Who belongs to this chat in Teams?", "¿Quién está en este chat de Teams?", "このTeamsチャットのメンバーを確認して"],
  ["teams.chatHosted", "What embedded media does that Teams chat message contain?", "¿Qué imágenes insertadas incluye el mensaje del chat?", "このチャットメッセージの埋め込み画像を表示して"],
  ["teams.postHosted", "Identify inline media on this Teams post", "¿Qué contenido incrustado tiene el mensaje del canal?", "Teamsチャネル投稿に埋め込まれた画像を調べて"],
  ["people.directory.lookup", "Find a colleague using their company email address", "¿A quién pertenece este correo corporativo?", "勤務先のメールから社内の人を探して"],
  ["people.reporting.manager", "Who is my supervisor?", "¿Quién es mi jefa?", "私の上司は誰ですか"],
  ["people.contacts.list", "List my personal contacts", "Enséñame mis contactos", "自分の連絡先を一覧で表示して"],
  ["people.contacts.folders", "Which contact folders are in Outlook?", "Enumera las carpetas de contactos de Outlook", "Outlookの連絡先フォルダーを一覧で見せて"],
  ["people.profile.languages", "List the languages in my profile", "¿Qué idiomas figuran en mi perfil?", "自分のプロフィールの言語を確認して"],
  ["people.profile.skills", "List the skills on my profile", "Enséñame las competencias de mi perfil", "プロフィールにあるスキルを表示して"],
  ["meetings.transcripts.list", "What transcripts exist for the meeting?", "Enumera las transcripciones de la reunión", "会議の文字起こし一覧を見せて"],
  ["meetings.transcripts.content", "Read the full transcript text for this meeting", "Lee el texto de la transcripción de la reunión", "会議の文字起こしの全文を読んで"],
  ["meetings.recordings.list", "List the recordings of this meeting", "Enumera las grabaciones de la reunión", "会議の録画を一覧にして"],
  ["meetings.attendance.records", "Who actually attended the online meeting?", "¿Quiénes asistieron a la reunión?", "会議に誰が出席したか教えて"],
  ["meetings.attendance.report", "How many attendees joined the meeting?", "¿Cuántos participantes asistieron a la reunión?", "この会議に参加者は何人いた？"],
  ["sharepoint.sites.root", "Locate our SharePoint root site", "Muestra el sitio raíz de SharePoint", "SharePointのルートサイトを表示して"],
  ["sharepoint.sites.children", "List the SharePoint subsites", "¿Qué subsitios hay en este sitio de SharePoint?", "SharePointのサブサイトを一覧で見せて"],
  ["sharepoint.items.list", "Which rows are on the selected SharePoint list?", "Lista los elementos de esta lista de SharePoint", "SharePointのこのリスト内の項目を見せて"],
  ["sharepoint.versions.list", "List previous versions of this SharePoint row", "Ver todas las versiones del elemento en SharePoint", "このSharePoint項目のバージョン一覧を確認して"],
  ["excel.functions.abs", "Calculate the absolute value in Excel", "Calcula el valor absoluto con Excel", "Excelで絶対値を求めて"],
  ["excel.functions.sqrt", "Compute a square root in Excel", "Calcula una raíz cuadrada en Excel", "Excelで平方根を計算して"],
  ["excel.worksheets.list", "What worksheets are in my Excel workbook?", "¿Qué hojas tiene mi libro de Excel?", "Excelのワークシート一覧を見せて"],
  ["excel.tables.list", "List the tables in the Excel workbook", "Ver las tablas de mi libro de Excel", "Excelのブックのテーブルを表示して"],
  ["excel.names.list", "List the defined names in an Excel workbook", "Enséñame los nombres definidos de Excel", "Excelで定義名の一覧を確認して"],
  ["calendar.appointment", "Reserve two hours for quiet work on Thursday", "Bloquéame veinte minutos para estudiar mañana", "自分の予定表に読書の時間を確保して、招待なし"],
  ["calendar.invite", "Arrange a meeting and invite the designers via email", "Convoca una reunión e invita a Elena por correo", "月曜に会議を作成してメールで皆を招待して"],
  ["calendar.accept", "Reply to the organizer that I'll join the meeting", "Dile al organizador que asistiré a la reunión", "主催者に会議に参加すると回答して"],
  ["calendar.decline", "Tell the organizer I won't attend the meeting", "Responde que no asistiré a la reunión", "主催者に会議は欠席と連絡して"],
  ["calendar.rescheduleMeeting", "Postpone our meeting and notify the guests attending", "Retrasa la reunión y avisa a los asistentes", "主催する会議を延期して参加者に連絡して"],
  ["calendar.cancel", "Call off the conference and notify those attending", "Cancela la reunión y notifica a los invitados", "主催の会議を取り消して参加者に通知して"],
  ["calendar.personal.namedView", "Check the schedule on my secondary calendar for Monday", "Ver la agenda del calendario secundario para marzo", "別のカレンダーで来週の予定を調べて"],
  ["calendar.personal.event", "What's my RSVP on this calendar event?", "¿Cuál fue mi respuesta al evento de calendario?", "この予定の出欠を教えて"],
  ["calendar.availability.schedule", "Check for free slots in my calendar", "Consulta mi disponibilidad en el calendario", "自分のカレンダーの空き時間を調べて"],
  ["calendar.personal.instances", "Show the exceptions for this recurring appointment in my calendar", "¿Qué fechas tiene la serie de mi calendario?", "この予定表の定期イベントの例外を表示して"],
  ["onenote.pages", "List my OneNote pages within this section", "Enumera las páginas de esta sección de OneNote", "個人のOneNoteセクションのページ一覧を表示して"],
  ["onenote.sharedPages", "List the pages from a shared OneNote section", "Lista las páginas de la sección que compartió otra persona en OneNote", "共有OneNoteのセクションのページを一覧にして"],
  ["onenote.text", "Read what was written on the selected OneNote page", "Lee el contenido guardado en la página de OneNote", "OneNoteページに書いてある内容を読み上げて"],
  ["onenote.appendPage", "Put a line at the foot of this OneNote page", "Agrega una línea al pie de la página de OneNote", "OneNoteのページの最下部に一行を追加して"],
  ["onenote.createPage", "Start another page in the OneNote section", "Crea una nueva página en la sección de OneNote", "OneNoteセクションで新規ページを作って"],
  ["tasks.planner.assignments", "Is this Planner task assigned to my account?", "¿Estoy entre los asignados a esta tarjeta de Planner?", "このPlannerタスクを自分が担当しているか確認して"],
  ["tasks.planner.assigned", "Which Planner tasks have been assigned to me?", "¿Qué tareas de Planner me asignaron?", "自分が担当するPlannerタスクを一覧で見せて"],
  ["tasks.todo.attachment", "Inspect this To Do attachment's size", "¿Cuánto pesa este adjunto de la tarea de To Do?", "To Doの指定した添付の大きさを調べて"],
  ["tasks.todo.attachments", "List all attachments on the selected To Do task", "¿Qué archivos adjuntos tiene esta tarea de To Do?", "このTo Doタスクの添付ファイル一覧を表示して"],
  ["tasks.todo.addStep", "Insert a packing step in my To Do task", "Incorpora un paso en mi tarea de To Do", "To Doのタスクにステップを加えて"],
  ["tasks.todo.checkStep", "Tick that step in my To Do checklist", "Desmarca el paso seleccionado en To Do", "To Doのステップをチェック済みにして"],
  ["tasks.planner.addStep", "Add an inspection step to the Planner checklist", "Añade un paso a esta tarjeta de Planner", "Plannerカードに新しいステップを足したい"],
  ["tasks.planner.details", "Show the checklist on my Planner card", "Quiero ver la descripción de la tarjeta de Planner", "Plannerのタスクに書いてある説明を読んで"],
  ["mail.rules.get", "Find out whether that Outlook rule is read-only", "Verifica si esta regla del buzón es de solo lectura", "このメールの仕分けルールの有効状態を確認して"],
  ["mail.rules.disable", "Switch off the Outlook sorting rule", "Apaga esta regla de la bandeja de entrada", "選択した仕分けルールを無効にして"],
  ["mail.messages.status", "Is there an option to unsubscribe in this message?", "¿Este boletín permite cancelar la suscripción?", "このメールの購読を解除できるか教えて"],
  ["mail.unsubscribe", "Opt out of further mail from this sender", "Dame de baja del boletín de correo", "このニュースレターの購読を解除して"],
  ["calendar.personal.view", "Show all appointments this week including repeat events", "Ver toda mi agenda semanal incluyendo reuniones recurrentes", "今週の予定を定期イベントも含め一覧で"],
  ["calendar.personal.instances", "List the occurrences of a recurring event in my calendar", "Enumera las repeticiones de la cita en mi calendario", "この予定表で定例のイベントの回を一覧にして"],
  ["calendar.personal.namedView", "Read my alternate calendar for Friday", "¿Qué tengo este jueves en el calendario alternativo?", "サブ予定表で今月の予定を教えて"],
  ["meetings.online.find", "Find the meeting with my join code", "Busca la reunión por el código de acceso", "参加コードから会議を探して"],
  ["meetings.online.get", "Are recordings allowed in this meeting?", "¿Se permite grabar la reunión?", "会議の録画の設定を調べて"],
  ["meetings.recordings.get", "What is the duration of this meeting recording?", "¿Cuánto dura esta grabación de la reunión?", "この会議の録画の長さは？"],
  ["people.reporting.directReports", "Who reports directly to me?", "¿Qué empleados reportan directamente a mí?", "私の直属の社員を一覧で"],
  ["files.drive.root.children.list", "Which files are at the top level of my drive?", "Lista el contenido del nivel superior de OneDrive", "OneDriveの最上層には何がある？"],
  ["onenote.childGroups", "Does my OneNote group hold other section groups?", "¿Qué grupos contiene ese grupo de OneNote?", "選んだOneNoteグループの子グループを確認"],
  ["sharepoint.columns.list", "List the field names for that SharePoint library", "¿Qué columnas contiene esta biblioteca de SharePoint?", "選んだSharePointライブラリの列名を表示"],
  ["teams.posts", "Show channel posts in Teams without replies", "Enumera las publicaciones del canal de Teams sin incluir respuestas", "Teamsチャネルの投稿数を返信を含めずに教えて"],
  ["teams.replies", "Who answered that channel post?", "¿Quién ha contestado al mensaje del canal?", "このチャネル投稿の返信を見たい"],
  ["teams.replyChannel", "Answer a Teams post with a question", "Responde a la publicación de Teams con una pregunta", "このチャネルの投稿に内容を確認したいと返信して"],
  ["mail.messages.organize", "Change the categories on that email", "Cambia las categorías de este correo", "このメールに分類を割り当てて"],
  ["mail.categories.recolor", "Switch the color of my Outlook category to blue", "Pon la categoría del buzón en rojo", "Outlookのカテゴリを黄色にして"],
  ["mail.messages.status", "Can I opt out of this email?", "¿Admite este mensaje de correo la opción de baja?", "配信停止が可能なメールですか？"],
  ["mail.send", "Email Ali a short note about lunch", "Envía un correo a Manuel sobre la comida", "打ち合わせ場所をメールで知らせて"],
  ["mail.createReply", "Keep a response to this email in drafts", "Guarda una respuesta al mensaje como borrador", "確認用の返信案を下書きに保存して"],
  ["tasks.todo.checklist", "How many steps of this To Do checklist are complete?", "¿Cuántos pasos completados hay en esta tarea de To Do?", "このTo Doタスクのチェックリストで完了したのは何件？"],
  ["tasks.planner.renameTask", "Retitle my Planner task Review", "Cambia el título de la tarjeta de Planner a Revisión", "Plannerのタスク名を見直し履歴に変更して"],

  ["tasks.todo.task", "Check the completion date of this To Do task", "Comprueba cuándo se terminó esta tarea de To Do", "このTo Doタスクの完了日を調べて"],
  ["tasks.planner.task", "Check whether the Planner task has been finished", "Comprueba si ya se completó la tarea de Planner", "Plannerのタスクはもう終わった？"],
  ["tasks.todo.step", "Check whether this To Do step is ticked", "Verifica si este paso de To Do está marcado", "To Doのこのステップはチェック済み？"],
  ["tasks.todo.checkStep", "Put a checkmark next to this step in To Do", "Pon una marca de verificación junto al paso de To Do", "To Doのこのステップにチェックを付けて"],
  ["tasks.todo.completeTask", "Set the status of this To Do task to done", "Pon la tarea de To Do en estado completado", "To Doのタスクを完了状態にして"],
  ["tasks.planner.completeTask", "Finish off this Planner card", "Termina esta tarjeta de Planner", "Plannerのタスクを終わらせて"],
  ["mail.rules.get", "Check if this inbox rule has been disabled", "Comprueba si se desactivó esta regla de correo", "受信ルールが無効になったか調べて"],
  ["mail.messages.status", "Check whether this email has an unsubscribe option", "Verifica si este correo permite darse de baja", "このメールで配信停止できるか調べて"],
  ["mail.messages.status", "Find out if the message has already been read", "Averigua si el correo ya está leído", "このメールが既読か調べて"],
  ["mail.messages.targets", "Check the follow-up flag on this message", "Comprueba la marca de seguimiento del mensaje", "メールのフラグの状態を教えて"],
  ["mail.messages.organize", "Clear the flag on this message", "Quita la marca de seguimiento del correo", "このメールからフラグを外したい"],
  ["mail.editDraft", "Make my existing draft more concise", "Haz más breve el borrador que guardé", "保存した下書きを簡潔にして"],
  ["mail.createDraft", "Compose an email for Lee but keep it unsent", "Redacta un correo y déjalo sin enviar", "メールの草稿を書いて送らずに残して"],
  ["mail.createReply", "Write back to that email and keep the response as a draft", "Redacta una contestación al correo y guárdala como borrador", "このメールに返す文を下書きにして"],

  ["tasks.planner.renameBucket", "Name this Planner bucket Alpha", "Llama a este depósito de Planner Alfa", "Plannerのバケットをアルファと名付けて"],
  ["tasks.planner.buckets", "Which buckets belong to this Planner plan?", "¿Qué depósitos contiene este plan de Planner?", "このPlannerのプラン内のバケットを挙げて"],
  ["tasks.planner.bucketTasks", "List the tasks under that Planner bucket", "¿Cuáles son las tareas dentro de ese depósito de Planner?", "Plannerのそのバケット配下にあるタスクは？"],
  ["tasks.todo.list", "What is the current name of this To Do list?", "¿Cómo se llama esta lista de To Do?", "そのTo Doリストの名前を教えて"],
  ["tasks.todo.renameStep", "Call that To Do checklist step Dispatch", "Ponle el nombre Enviar al paso de To Do", "To Doのステップを発送と名付けて"],
  ["mail.folders.rename", "Name this Outlook folder Autumn", "Dale el nombre Otoño a esta carpeta de correo", "受信トレイのフォルダーを秋という名前にしたい"],
  ["mail.notes.get", "Remind me what this Outlook note is called", "Dime cómo se llama esta nota de Outlook", "このOutlookのメモに付けたタイトルは何？"],
  ["sharepoint.types.list", "Which content types can I pick for that SharePoint library?", "¿Qué tipos de contenido hay en esa biblioteca de SharePoint?", "SharePointのそのライブラリ内のコンテンツタイプを教えて"],
  ["onenote.groupSections", "List all the sections stored within that OneNote section group", "Enumera las secciones que pertenecen a mi grupo de secciones de OneNote", "OneNoteのグループ配下にあるセクションを列挙して"],
  ["onenote.childGroups", "List the groups inside this OneNote section group", "¿Qué grupos hay dentro del grupo de secciones de OneNote?", "このOneNoteセクショングループ内の子グループを表示"],

  ["teams.chatMessages", "List messages in this chat", "Enumera los mensajes de este chat", "このチャットのメッセージ一覧を表示"],
  ["teams.chatMessage", "Read the text of the selected message in the chat", "Lee el texto de este mensaje en el chat", "チャットのこのメッセージの本文を読んで"],
  ["teams.posts", "Browse recent channel posts", "Enséñame las publicaciones del canal", "チャネルの最近の投稿を一覧で"],
  ["teams.post", "What does that channel post say?", "¿Qué dice la publicación seleccionada del canal?", "そのチャネル投稿に何と書いてある？"],
  ["teams.replies", "List replies under this Teams post", "¿Qué respuestas tiene la publicación de Teams?", "このTeams投稿の返信一覧は？"],
  ["teams.reply", "Read the actual wording of this Teams reply", "Lee el contenido de la respuesta en Teams", "Teamsでこの返信の本文を確認"],
  ["teams.chat", "Is this Teams chat hidden?", "¿Está oculto este chat de Teams?", "このTeamsチャットは非表示ですか？"],
  ["teams.hideChat", "Make this chat invisible to me", "Quiero ocultar este chat", "自分のチャット一覧からこのチャットを隠して"],
  ["teams.chatMembers", "List the participants in my chat", "Muéstrame los participantes en mi chat", "チャットの参加者一覧を知りたい"],
  ["teams.chatMember", "What role does this chat member have?", "Mira el rol de este miembro del chat", "このチャット参加者の役割は何？"],
  ["teams.channelMember", "What is this channel member's role?", "Quiero ver el rol de este miembro del canal", "このチャネルのメンバーの役割を調べて"],
  ["teams.channel", "Is the selected channel archived?", "¿Se archivó el canal seleccionado?", "このチャネルはアーカイブ済み？"],
  ["teams.memberPresence", "Is this chat member online now?", "¿Está disponible esta persona del chat?", "このチャットメンバーはオンライン？"],
  ["teams.replyHosted", "Which images are embedded in this channel reply?", "¿Qué imágenes hay insertadas en esta respuesta del canal?", "このチャネル返信に埋め込まれた画像は？"],
  ["tasks.todo.checklist", "Which steps does the selected To Do task have?", "¿Qué pasos incluye la tarea seleccionada de To Do?", "このTo Doタスクのステップを一覧で"],
  ["tasks.todo.step", "When was the To Do step checked?", "¿Cuándo se marcó este paso en To Do?", "To Doのステップをチェックした日時を知りたい"],
  ["tasks.todo.checkStep", "Set this To Do step to checked", "Deja marcado este paso en To Do", "To Doのステップにチェックを付けて"],
  ["tasks.todo.task", "What's the reminder on this To Do task?", "¿Qué recordatorio tiene mi tarea de To Do?", "このTo Doタスクのリマインダーは？"],
  ["tasks.planner.details", "Read the task description on this Planner card", "Lee la descripción de la tarjeta en Planner", "Plannerのタスクの説明を見せて"],
  ["tasks.planner.assignments", "How many people are assigned to this Planner task?", "¿Cuántas personas tienen asignada esta tarea de Planner?", "このPlannerタスクの担当者は何人？"],
  ["tasks.planner.completeTask", "Change this Planner task's progress to 100%", "Sube al 100% el progreso de esta tarea de Planner", "Plannerタスクの進捗率を100%にして"],
  ["tasks.planner.task", "What percent of this Planner task is complete?", "¿Qué porcentaje lleva completado esta tarea en Planner?", "このPlannerタスクの進捗率は何パーセント？"],
  ["mail.messages.status", "Does this message have an attachment?", "¿Incluye este correo archivos adjuntos?", "このメールに添付ファイルはある？"],
  ["mail.attachments.list", "Show file names and sizes attached to this message", "Dime los nombres y tamaños de los adjuntos de este mensaje", "このメールに添付されたファイルの名前とサイズを教えて"],
  ["mail.folders.get", "What is the unread count for that Outlook folder?", "¿Cuántos mensajes no leídos tiene la carpeta de Outlook?", "Outlookのこのフォルダの未読件数を知りたい"],
  ["mail.folders.message", "Is that message in this folder a draft?", "¿Es borrador ese correo de esta carpeta?", "このフォルダーのメッセージが下書きか確認したい"],
  ["mail.categories.get", "What color is this Outlook category?", "¿De qué color es esta categoría de Outlook?", "このOutlookの分類は何色？"],
  ["mail.categories.recolor", "Set this Outlook category's colour to green", "Pon esta categoría de correo en verde", "このメールの分類色を緑にして"],
  ["mail.createDraft", "Prepare an unsent note by email for Lee", "Deja preparado un correo nuevo para Luis", "送信はせずに新しいメールを書いて"],
  ["mail.editDraft", "Replace the body in my saved email draft", "Sustituye el texto de mi borrador de correo", "保存済みの下書きの本文を差し替えて"],
  ["mail.createReply", "Set up a reply draft to that email", "Prepara un borrador de respuesta a ese mensaje", "このメールへの返信の下書きを用意して"],
  ["mail.messages.organize", "Apply a follow-up marker to the email", "Pon una bandera de seguimiento en este mensaje", "このメールにフラグを立てて"],
  ["mail.messages.targets", "Which messages are marked for follow-up?", "¿Cuáles de mis correos tienen marca de seguimiento?", "フラグ付きのメールを一覧で見せて"],
  ["mail.folders.rename", "Change this folder's display name in Outlook", "Cambia cómo se llama la carpeta en Outlook", "Outlookフォルダの表示名を修正して"],
  ["people.contacts.get", "What is this contact's job title?", "¿Cuál es el puesto de este contacto?", "この連絡先の役職を確認して"],
  ["people.contacts.folderContact", "Get this contact's business number from my Clients folder", "Busca el número de trabajo del contacto en la carpeta Clientes", "顧客フォルダの連絡先の勤務先電話を教えて"],
  ["people.contacts.folderPhoto", "What are the dimensions of my folder contact’s picture?", "¿Cuánto mide la imagen de este contacto de la carpeta?", "フォルダー内の連絡先の写真の大きさは？"],
  ["people.contacts.folderImage", "Show the actual photo of the contact in that folder", "Muestra la imagen del contacto de la carpeta", "フォルダー内の連絡先の写真そのものを見たい"],
  ["onenote.page", "When was this page created in OneNote?", "¿Qué día se creó esta página en OneNote?", "このOneNoteページの作成日時は？"],
  ["onenote.pages", "List all page titles in this OneNote section", "Enumera los títulos de las páginas de esta sección en OneNote", "このOneNoteセクションのページ名一覧を出して"],
  ["onenote.appendPage", "Put another paragraph at the bottom of this notebook page", "Agrega una línea al final de esta página del bloc", "ノートブックのページに一文を書き足して"],
  ["calendar.rescheduleAppointment", "Move this appointment to a later time without inviting anyone", "Pasa la cita de mi calendario a más tarde", "個人予定の開始時間を遅くしたい"],
  ["calendar.rescheduleMeeting", "Shift my meeting to the next day and send the update", "Cambia la reunión al día siguiente y avisa al resto", "会議を翌日に変更して参加者に知らせて"],
  ["calendar.accept", "Respond that I will be there for the meeting", "Comunica al organizador que voy a asistir", "主催者に参加と回答して"],
  ["calendar.tentativelyAccept", "RSVP that I may be able to attend the meeting", "Responde al organizador con un quizá", "主催者に仮参加で返信して"],
  ["calendar.cancel", "Cancel the meeting I'm hosting for everyone", "Cancela la reunión que estoy organizando", "自分が主催の会議を取り消して"],
  ["calendar.decline", "Tell the organizer I can't make the meeting", "Dile al organizador que no asistiré", "主催者に欠席で返事して"],
];

export async function evaluateRoles() {
  const selection = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const actions = [...operations, ...[...extraReads, ...extraChanges].map(c => c.operation)];
  const stats = {};
  for (const [index, locale] of ["en", "es", "ja"].entries()) {
    const row = stats[locale] = { total: pairs.length, first: 0, top3: 0, off: 0, opposite: 0, misses: [], offMisses: [] };
    for (const pair of pairs) {
      const action = actions.find(op => op.op === pair[0]);
      assert.ok(action, pair[0]);
      for (const state of ["on", "off", "hidden"]) {
        const grant = {
          rights: selection.rights.filter(r => state === "on" || r.id !== action.right), rev: "x", recheck() {},
          eligible: selection.rights.filter(r => state !== "hidden" || r.id !== action.right)
            .map(r => ({ ...r, status: r.id === action.right ? state : "on" })),
        };
        const result = await selection.discovery.discover(grant, { task: pair[index + 1], locale }, {})
          .catch(e => { assert.equal(e.code, "unavailable"); return ""; });
        const lines = result.split("\n").slice(1);
        const winner = actions.find(a => lines[0]?.startsWith(a.op + "("));
        assert.ok(Buffer.byteLength(result) <= 3440);
        if (state === "on") {
          row.first += Number(winner === action);
          row.top3 += Number(lines.slice(0, 3).some(line => line.startsWith(action.op + "(")));
          row.opposite += Number(winner && (winner.effect === "read") !== (action.effect === "read") || false);
          if (winner !== action) row.misses.push([action.op, winner?.op]);
        } else {
          assert.ok(!result.includes(action.op + "("));
          if (state === "off") {
            if (lines[0]?.startsWith(action.right + " ") && lines[0].endsWith(" off")) row.off++;
            else row.offMisses.push([action.op, lines[0]?.split("(")[0]]);
          } else {
            assert.ok(!lines[0]?.startsWith(action.right + " "));
            assert.ok(!winner || winner.effect === "read", locale + " " + action.op + " hidden suggested " + winner?.op);
          }
        }
      }
    }
  }
  return stats;
}

test("workload roles, state inspection, and state changes", async () => {
  const stats = await evaluateRoles();
  for (const [locale, row] of Object.entries(stats)) {
    assert.equal(row.opposite, 0, locale);
    assert.ok(row.first >= row.total * 0.9 && row.off >= row.total * 0.9, JSON.stringify(row));
  }
});
