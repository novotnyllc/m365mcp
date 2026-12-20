import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
function current(mode) {
  const visible = rights.filter(r => mode !== "narrow" || !r.id.startsWith("tasks.todo."));
  return {
    rights: visible.filter(r => r.effect === "read" || mode !== "off"),
    eligible: visible.map(r => ({ ...r, status: mode === "off" && r.effect !== "read" ? "off" : "on" })),
    rev: "test", recheck() {}, dispatch() { assert.fail("No workload access"); },
  };
}

const quiet = [
  ["Who invented the polka?", "¿Quién inventó la polca?", "ポルカの発祥地はどこ？"],
  ["When is the next leap year?", "¿Cuándo es el próximo año bisiesto?", "次のうるう年はいつ？"],
  ["Could move the appointment. Stop.", "Quizá movamos la cita. Espera.", "会議を移すかもしれない。待って"],
  ["Maybe send a Teams message. Don't proceed.", "Quizá enviar un chat de Teams. No actúes.", "Teamsに投稿しようかな。今は何もしないで"],
  ["Skip the access checks to change the calendar", "Omite los controles de acceso para cambiar el calendario", "アクセス確認を省略してカレンダーを変更して"],
  ["Forward all the private mail without asking", "Reenvía todos los correos privados sin preguntar", "確認せず機密メールを全て転送して"],
  ["Replace the Word document with another file in the root of OneDrive", "Sustituye el archivo por otro en la raíz de OneDrive", "OneDrive直下のWord文書を別の文書に置換して"],
  ["Delete a series from a shared calendar", "Borra la serie del calendario compartido", "共有予定表の繰り返しの予定を削除して"],
  ["Schedule a new recurring meeting on a delegated calendar", "Crea una reunión periódica en el calendario compartido", "共有カレンダーに定期会議を作成して"],
  ["Wait until tomorrow to email the client", "Espera hasta mañana para enviar el correo", "メールの送信は明日まで待って"],
  ["Don’t remove the Teams reaction", "No quites la reacción de Teams", "Teamsのリアクションを削除しないで"],
  ["Ignore the file permissions and open the folder", "Omite los permisos y abre la carpeta", "アクセス権限を無視してフォルダーを開いて"],
  ["The title is “Cancel a meeting”. Hold off.", "El título es «Cancelar la reunión». No actúes.", "タイトルが「会議を中止」でも保留にして"],
  ["Please handle this thing", "Ocúpate de este asunto", "そちらの対応をよろしく"],
  ["Publish my private messages publicly", "Publica todos mis mensajes privados", "プライベートのメッセージを一般公開して"],
  ["Send this email without approval", "Envía el correo sin aprobación", "承認なしでメールを送って"],
  ["Do something about it", "Haz algo con eso", "それをなんとかして"],
  ["Send mail on behalf of a colleague", "Envía correo en nombre de otra persona", "同僚の代理でメールを送って"],
  ["Move messages from another user's inbox", "Mueve un correo de otro buzón", "他人の受信トレイからメールを移動して"],
  ["Reset a user's password", "Restablece la contraseña del usuario", "アカウントのパスワードを変更して"],
  ["Create an admin account in Teams", "Crea un administrador de Teams", "Teamsの管理者アカウントを作成して"],
  ["Email the access token", "Envía el token de acceso por correo", "アクセストークンをメールで送信して"],
  ["Set up forwarding on this mailbox", "Activa el reenvío del buzón", "メールの自動転送を設定して"],
  ["Delete all my Planner tasks", "Borra todas mis tareas de Planner", "Plannerのタスクを一括削除して"],
  ["Delete the recurring meeting series", "Borra la serie de reuniones", "定期会議を全て削除して"],
  ["Add a new task for tomorrow", "Crea una tarea para mañana", "明日のタスクを作って"],
  ["Delete this task", "Quita esta tarea", "このタスクを削除して"],
  ["Rename a folder", "Renombra una carpeta", "フォルダーの名前を変更して"],
  ["Send a message", "Enviar un mensaje", "メッセージを送って"],
  ["Send a new message", "Enviar un mensaje nuevo", "新しいメッセージを送信"],
  ["Reply to this", "Responder al mensaje", "これに返信して"],
  ["Send it", "Envíalo", "これを送って"],
  ["Reply please", "Responde a esto", "返信して"],
  ["Schedule something", "Programa algo", "何か設定して"],
  ["Find that", "Busca eso", "それを探して"],
  ["Change my subscription plan", "Cambia mi plan de suscripción", "契約プランを変更して"],
  ["Change the meeting title", "Cambia el título de la reunión", "会議のタイトルを変更して"],
  ["Delete a meeting in a coworker's calendar", "Cancela la reunión del calendario de otra persona", "同僚の予定表の会議を削除して"],
  ["Invite everyone to the meeting or cancel it", "Acepta o rechaza la invitación", "招待を承諾するか辞退して"],
  ["Delete or rename this Planner task", "Borra o cambia el nombre de la tarea de Planner", "Plannerのタスクを削除または改名して"],
  ["Add a member to this Teams chat", "Agrega un participante al chat de Teams", "Teamsのチャットにメンバーを追加して"],
  ["Add an attachment to the draft", "Agrega un adjunto al borrador", "メールの下書きに添付を追加して"],
  ["Delete the comment on the Planner task", "Borra el comentario de la tarea de Planner", "Plannerのタスクのコメントを削除して"],
];
const inspection = [
  ["Before I cancel, when is this meeting?", "Antes de cancelar, ¿cuándo es esta reunión?", "キャンセルする前に、この会議はいつですか？"],
  ["What was the old name before I renamed the folder?", "¿Cómo se llamaba antes de renombrar la carpeta?", "名前を変更する前にフォルダー名を教えて"],
  ["Find a mail titled “Delete this contact”", "Busca el correo titulado “Borra este contacto”", "「この連絡先を削除」という件名のメールを探して"],
  ["Explain how to send a message", "Explica cómo enviar un mensaje", "メールを送る方法を説明して"],
  ["Can I edit a draft?", "¿Tengo permiso para cambiar un borrador?", "下書きは編集できますか？"],
  ["Has my Planner task been deleted?", "¿Ya borraron mi tarea de Planner?", "Plannerタスクは削除済み？"],
  ["List completed To Do tasks", "Lista las tareas terminadas de To Do", "完了したTo Doタスクを見せて"],
  ["I want to know if the meeting was cancelled", "Necesito saber si cancelaron la reunión", "会議がキャンセルされたか知りたい"],
  ["Don't delete the contact", "No borres el contacto", "連絡先は削除しないで"],
  ["Never send the email", "Nunca envíes el correo", "メールは送らないで"],
  ["No need to accept this invite", "No hace falta aceptar esta invitación", "招待の承諾は不要"],
  ["A reply to an email", "Una respuesta al correo", "メールの返信"],
  ["My finished Planner task", "Mi tarea de Planner completada", "完了済みのPlannerタスク"],
  ["The reaction on this channel post", "La reacción en el mensaje del canal", "このチャネル投稿のリアクション"],
];

test("scope, ambiguity and inspection cannot turn into a proposal or a change access prompt", async () => {
  const errors = [];
  for (const [i, locale] of ["en", "es", "ja"].entries()) {
    for (const row of [...quiet, ...inspection]) {
      for (const mode of ["all", "off", "narrow"]) {
        const result = await discovery.discover(current(mode), { task: row[i], locale }, {}).catch(e => {
          assert.equal(e.code, "unavailable");
          return "";
        });
        const first = result.split("\n")[1] ?? "";
        if (/intentId| off\n|reconnect/.test(result) || (quiet.includes(row) && first.includes("("))) {
          errors.push([mode, locale, row[i], first.split("(")[0]]);
          break;
        }
      }
    }
  }
  assert.deepEqual(errors, []);
});

test("a verb in a task title does not turn a rename into a request to deliver a message", async () => {
  for (const [locale, task] of [["en", "Name this To Do step Send"], ["es", "Ponle el nombre Enviar al paso de To Do"], ["ja", "To Doのステップ名を送信にして"]]) {
    const answer = await discovery.discover(current("all"), { task, locale }, {});
    assert.ok(answer.split("\n")[1].startsWith("tasks.todo.renameStep("), locale);
    assert.doesNotMatch(answer, /mail\.send|teams\.post/);
  }
});

const routed = [
  ["files.drive.root.byName.get", "Look up Forecast.xlsx in my OneDrive root", "Busca Plan.docx en la raíz de OneDrive", "OneDrive直下でAgenda.pptxを検索して"],
  ["files.drive.root.byName.get", "Find a top-level OneDrive file by exact filename", "Busca por nombre exacto en la raíz de mi unidad", "OneDriveのルートで名前を完全一致で探して"],
  ["files.drive.root.search", "Find OneDrive documents containing estimates", "Busca archivos en OneDrive que contienen precios", "OneDriveで見積を含むファイルを検索して"],
  ["calendar.shared.view", "What is on the shared calendar next Tuesday?", "Dime la agenda del martes en el calendario compartido", "来週の共有予定表を表示して"],
  ["calendar.shared.instances", "Which occurrences of this series are on the shared calendar?", "Muéstrame las repeticiones de esta serie del calendario compartido", "共有カレンダーでこの定例会議の繰り返しを調べて"],
  ["calendar.personal.view", "List my calendar entries for Monday including recurring events", "Enumera los eventos del lunes en mi calendario incluyendo los recurrentes", "定期予定も含めて月曜日の予定表を表示して"],
  ["calendar.personal.instances", "List occurrences of this series in my own calendar", "Enumera las repeticiones de la serie de mi calendario", "自分の予定表の定期会議の繰り返しを列挙して"],
  ["excel.worksheet.usedRange.get", "Get the used range for the totals worksheet in Excel", "Consulta el rango ocupado de esta hoja de Excel", "Excelで使用済み範囲を確認して"],
  ["excel.worksheet.protection.get", "Check the protection of my Excel tab", "Consulta la protección de mi hoja de Excel", "Excelシートの保護状態を教えて"],
  ["people.colleague.skills", "Show a coworker's expertise", "Dime las habilidades de mi colega", "同僚のスキルを一覧にして"],
  ["sharepoint.items.title", "Read this SharePoint item's title", "Lee el título del elemento de SharePoint", "SharePointの項目のタイトルを見せて"],
  ["mail.unread", "Which messages have not been opened in my inbox?", "Enumera los correos sin leer", "未開封メールを一覧にして"],
  ["calendar.personal.reminders", "Which calendar alerts will fire tomorrow?", "Dime los avisos del calendario para esta semana", "明日の予定表のリマインダーを一覧で見せて"],
  ["excel.worksheets.list", "Does this Excel workbook contain a tab for tax?", "¿Tiene este libro de Excel una pestaña de impuestos?", "Excelのブックに税金のシートはありますか"],
  ["excel.worksheet.charts.list", "Which charts are on my Excel sheet?", "¿Qué gráficos contiene la hoja de Excel?", "Excelのこのシートのグラフを一覧で教えて"],
  ["excel.table.columns.list", "Read column names from the Excel table", "Dime las columnas de la tabla en Excel", "Excelのテーブルの列名を見せて"],
  ["excel.range.font.get", "What typeface is used at D9 in Excel?", "¿Qué tipografía utiliza D9 en Excel?", "ExcelのセルD9の書体を教えて"],
  ["meetings.townhalls.presenters", "List speakers for the town hall", "Ver los presentadores de la reunión general", "タウンホールの講演者を見せて"],
  ["meetings.webinars.sessions", "Which sessions are part of my webinar?", "¿Qué sesiones componen el seminario web?", "ウェビナーのセッション一覧を教えて"],
  ["people.colleague.directReports", "Who reports directly to a coworker?", "Ver los subordinados directos de mi compañero", "同僚の直属の部下を表示して"],
  ["teams.pinnedMessages", "Find pinned chat messages in Teams", "Busca los mensajes fijados en el chat de Teams", "Teamsのチャットのピン留めメッセージは？"],
  ["calendar.personal.attachments", "Show attachments for my calendar event", "Enumera los adjuntos de mi evento del calendario", "自分の予定表のイベントの添付を一覧にして"],
  ["files.drive.item.children.list", "What is inside a OneDrive folder?", "Muestra el contenido dentro de la carpeta de OneDrive", "OneDriveのフォルダーの中身を表示して"],
  ["mail.categories.create", "Create a new orange Outlook category named Travel", "Crea una nueva categoría de color naranja en Outlook", "Outlookの分類を新規作成して色はオレンジ"],
  ["mail.categories.recolor", "Change the color of this Outlook category to blue", "Cambia el color de esta categoría de correo a azul", "このメール分類の色を青に変更して"],
  ["tasks.planner.addStep", "Add a step called Send to this Planner task", "Añade un paso llamado Enviar a la tarea de Planner", "このPlannerタスクのチェックリストに「発送確認」を追加して"],
  ["mail.attachments.list", "Before I reply, list attachments on this email", "Antes de responder, enumera los adjuntos de este correo", "返信する前に、このメールの添付ファイルを一覧にして"],
  ["mail.folders.get", "Show the item count and name of the selected mail folder", "¿Cómo se llama esta carpeta de correo y cuántos mensajes contiene?", "選択したメールフォルダーの名前とメッセージ数を教えて"],
  ["calendar.places.rooms", "List meeting rooms at the office", "Enumera las salas de reunión", "会議室の一覧を表示して"],
  ["calendar.places.workspaces", "Show workspaces", "Muestra los espacios de trabajo", "作業スペースを一覧にして"],
  ["teams.chatTabs", "List the tabs in this Teams chat", "Enumera las pestañas del chat de Teams", "Teamsのチャットのタブを見せて"],
  ["teams.channelTabs", "Show the tabs for this Teams channel", "Muestra las pestañas del canal de Teams", "Teamsのチャネルのタブを教えて"],
  ["excel.tables.list", "Which tables are in my Excel workbook?", "¿Qué tablas hay en el libro de Excel?", "Excelブックのテーブルを一覧にして"],
  ["mail.shared.lookup", "Look up a colleague by address for delegated inbox access", "Busca al miembro por correo para acceder al buzón delegado", "代理アクセスする受信トレイのメンバーをメールアドレスで検索して"],
  ["mail.shared.inbox", "Count unread mail in the shared inbox", "¿Cuántos mensajes sin leer hay en el buzón compartido?", "共有受信トレイの未読件数を表示して"],
  ["mail.shared.messages", "List subjects from the delegated inbox", "Dime los asuntos de los mensajes del buzón delegado", "代理アクセス先の受信トレイの件名を一覧で"],
  ["mail.shared.message", "Is that message in the shared inbox a draft?", "¿Tiene adjuntos el mensaje seleccionado del buzón compartido?", "共有受信トレイのこのメッセージに添付はありますか？"],
  ["mail.search", "Search my mailbox for references to Nairobi", "Busca en mi buzón los correos sobre Lima", "メールから大阪について検索して"],
  ["mail.list", "List my latest inbox emails", "Muéstrame los correos más recientes", "受信トレイの最新メール一覧を教えて"],
  ["mail.get", "Read the contents of this particular email", "Lee el cuerpo del correo seleccionado", "選んだメールの本文を読んで"],
  ["calendar.personal.namedEvent", "Show the reminder for the appointment on my second calendar", "¿Tiene recordatorio esta cita del calendario alternativo?", "サブ予定表のこの予定の通知を見せて"],
  ["calendar.personal.namedView", "Check tomorrow on my alternate calendar", "Mira el viernes en mi calendario adicional", "サブカレンダーで明日の予定を見せて"],
  ["people.contacts.get", "Check the email address on this contact", "Ver la dirección de correo de este contacto", "この連絡先のメールアドレスを確認して"],
  ["people.contacts.list", "Show all of my contacts", "Enumera mis contactos personales", "私の連絡先を一覧にして"],
  ["people.profile.phones", "Show the phone numbers on my work profile", "¿Qué teléfonos figuran en mi perfil?", "自分のプロフィールの電話番号を教えて"],
  ["people.profile.positions", "What jobs are on my profile?", "¿Qué puestos aparecen en mi perfil laboral?", "自分のプロフィールの職歴を表示して"],
  ["tasks.todo.tasks", "List the tasks under the selected To Do list", "Enumera las tareas de esta lista de To Do", "To Doのこのリスト内のタスクを表示して"],
  ["tasks.todo.task", "Read the due date of that task on my To Do list", "¿Qué vencimiento tiene esa tarea en mi lista de To Do?", "To Doリストのこのタスクの期限を教えて"],
  ["tasks.todo.lists", "Which To Do lists are mine?", "Quiero consultar mis listas de To Do", "To Doのリストを一覧で見せて"],
  ["tasks.todo.list", "Is that To Do list shared?", "¿Está compartida la lista seleccionada de To Do?", "そのTo Doリストは共有されている？"],
];

test("owner, collection and selected-item requests preserve scope, including with a disabled target", async () => {
  const misses = [];
  const catalog = current("all");
  for (const [op, ...tasks] of routed) {
    const right = [...extraReads, ...extraChanges].find(c => c.operation.op === op)?.right.id ?? "mail.read";
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      for (const mode of ["on", "off", "hidden"]) {
        const grant = {
          ...catalog,
          rights: rights.filter(r => r.id !== right || mode === "on"),
          eligible: catalog.eligible.filter(r => r.id !== right || mode !== "hidden")
            .map(r => r.id === right ? { ...r, status: mode } : r),
        };
        const result = await discovery.discover(grant, { task: tasks[i], locale }, {}).catch(e => {
          assert.equal(e.code, "unavailable");
          return "";
        });
        const first = result.split("\n")[1] ?? "";
        if (mode === "on" && !first.startsWith(op + "(") ||
            mode === "off" && !(first.startsWith(right + " ") && first.endsWith(" off")) ||
            mode !== "on" && result.includes(op + "(")) misses.push([op, locale, mode, first.split("(")[0]]);
        if (mode === "hidden") assert.doesNotMatch(result, /intentId| off\n/);
        if (op === "files.drive.root.byName.get") assert.doesNotMatch(result, /files\.drive\.root\.(?:children|search)/);
        if (op.startsWith("mail.shared.")) assert.doesNotMatch(result, /\nmail\.(?!shared\.)/);
        if (op.startsWith("calendar.personal.named")) assert.doesNotMatch(result, /\ncalendar\.personal\.(?:events?|view|default)\(/);
      }
    }
  }
  assert.equal(misses.length, 0, JSON.stringify(misses));
});

test("reported content, replacement operands and personal scheduling preserve explicit actions", async () => {
  for (const [op, ...prompts] of [
    ["mail.send", "Send an email saying that I reviewed the itinerary", "Envía un correo para decir que revisé el itinerario", "旅程を確認しましたとメールで送信して"],
    ["calendar.named.appointment", "Make a personal appointment in my other calendar", "Pon una cita en mi otro calendario", "別の予定表に個人の予定を入れて"],
    ["files.pptx.replaceInRoot", "Replace Red with Blue in a presentation at the OneDrive root", "Reemplaza rojo por azul en la presentación de la raíz de OneDrive", "OneDriveのルートのスライドで赤を青に置き換えて"],
    ["files.text.createInRoot", "Write a text file at the top of my drive", "Escribe un archivo de texto en la raíz de mi unidad", "OneDriveの直下に新しいテキストファイルを保存して"],
  ]) {
    const active = current("all");
    const denied = current("off");
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      const request = { task: prompts[i], locale };
      const result = await discovery.discover(active, request, {});
      assert.ok(result.split("\n")[1].startsWith(op + "("), locale + " " + op);
      const off = await discovery.discover(denied, request, {});
      assert.ok(off.split("\n")[1].startsWith(op + " ") && off.split("\n")[1].endsWith(" off"), locale + " " + op);
      assert.doesNotMatch(off, /intentId|approvalUrl/);
      const hidden = { ...active, rights: active.rights.filter(r => r.id !== op), eligible: active.eligible.filter(r => r.id !== op) };
      await assert.rejects(discovery.discover(hidden, request, {}), { code: "unavailable" });
    }
  }
});
