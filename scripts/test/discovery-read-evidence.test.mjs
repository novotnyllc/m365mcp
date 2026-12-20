import assert from "node:assert/strict";
import test from "node:test";
import { extraReads, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });

const examples = {
  "sharepoint.lists.list": ["Which lists does this SharePoint site contain?", "¿Qué listas están en mi sitio de SharePoint?", "このSharePointサイト内のリスト一覧を確認"],
  "sharepoint.items.file": ["File metadata for this SharePoint list item", "Metadatos del archivo de este elemento de lista de SharePoint", "SharePointのリストのこの項目のファイルの詳細"],
  "excel.drive.worksheets": ["Which sheets are in the Excel workbook selected from the file list?", "Hojas del libro Excel elegido de la lista de archivos", "ファイル一覧で選択したExcelブックのシート名を一覧で確認"],
  "excel.drive.tables": ["List tables in my Excel workbook from the file listing", "¿Qué tablas tiene el libro Excel de la lista de archivos?", "ファイル一覧で選んだExcelブックのテーブル名は？"],
  "excel.drive.worksheet": ["Details of this sheet in the Excel workbook from the file list", "Detalles de esta hoja del libro de la lista de archivos", "ファイル一覧のExcelブックのこのシートを確認"],
  "excel.drive.table": ["Show details of that table in the listed Excel workbook", "Detalles de esta tabla del Excel seleccionado de la lista de archivos", "ファイル一覧のExcelブックで指定したテーブルの詳細"],
  "excel.drive.range": ["Read values in C5:D8 of the workbook selected from the file list", "Valores de C5:D8 en el libro Excel de la lista de archivos", "ファイル一覧のブックの範囲C5:D8の値を教えて"],
  "teams.joined": ["Which teams am I part of in Teams?", "¿A qué equipos de Teams pertenezco?", "自分の所属しているチームをTeamsで確認したい"],
  "teams.members": ["Show members of this team in Teams", "Miembros del equipo elegido de Teams", "このチームのメンバーをTeamsで表示"],
  "files.document.docx": ["Read the text of the Word document about reporting rules in OneDrive", "Lee el contenido del DOCX de reglas del club en OneDrive", "OneDriveのルール集のWord文書の本文を表示"],
  "onenote.sharedText": ["Read the page about contacts in the shared OneNote notebook", "Lee la página de contactos de mi bloc compartido de OneNote", "共有のOneNoteで連絡先ページの内容を読んで"],
  "onenote.pages": ["Which pages in this OneNote section were modified?", "¿Qué páginas tiene esta sección de OneNote y cuándo se modificaron?", "OneNoteのセクション内のページ一覧と更新日時は？"],
  "mail.settings.locale": ["Check my Outlook time zone", "Dime el huso horario del buzón de Outlook", "Outlookのタイムゾーンを教えて"],
  "meetings.townhalls.registrationQuestions": ["Which registration fields are required for the town hall?", "Campos de registro obligatorios de la asamblea virtual", "タウンホールの登録時の質問を確認"],
  "calendar.personal.namedAttachments": ["Show attachments to this event on my secondary calendar", "Adjuntos del evento del calendario adicional", "既定以外のカレンダーの予定の添付ファイルを確認"],
  "tasks.planner.bucketTasks": ["List the tasks in this Planner bucket", "Enumera las tareas de este depósito de Planner", "Plannerのこのバケット内のタスク一覧"],
  "onenote.groupSections": ["Which sections belong to the selected OneNote section group?", "Secciones del grupo de secciones de OneNote", "OneNoteのセクショングループのセクション一覧"],
  "teams.channelMembers": ["List each member's role in this Teams channel", "Dime el rol de cada participante del canal de Teams", "このTeamsチャネルのメンバーそれぞれの役割は？"],
  "teams.channelMember": ["What role does this member have in the Teams channel?", "¿Qué rol tiene este miembro del canal de Teams?", "Teamsチャネルのこのメンバーの役割を教えて"],
  "teams.chatMessage": ["Who was mentioned in this Teams chat message?", "¿A quién menciona ese mensaje del chat de Teams?", "そのTeamsのチャットのメッセージのメンションを確認"],
  "teams.chatMessages": ["Show timestamps for the messages in this Teams chat", "Fechas de los mensajes de este chat de Teams", "このTeamsチャットのメッセージ一覧と送信日時は？"],
  "mail.settings.hours": ["Which working days are configured in Outlook?", "¿Qué jornada laboral figura en Outlook?", "Outlookの勤務曜日を教えて"],
  "meetings.webinars.registrationSettings": ["Is the webinar waitlist enabled?", "¿Hay lista de espera en el seminario web?", "ウェビナーのキャンセル待ちは有効ですか"],
  "people.shared.contacts": ["Which companies appear in our shared contacts folder?", "¿Qué empresas figuran en la carpeta de contactos que compartimos?", "共用の連絡先フォルダーの会社名を表示"],
  "excel.worksheet.range.get": ["Show formulas in Excel D7:G9", "Valores de D7:G9 en Excel", "ExcelのD7:G9の値を確認"],
  "calendar.shared.instances": ["Show occurrences of the recurring event in the shared calendar", "Fechas de la serie periódica del calendario compartido", "共有予定表の定期イベントの各回を確認"],
  "files.sharepoint.libraries": ["Show the libraries available on our SharePoint site", "Enumera las bibliotecas del sitio de SharePoint", "SharePointサイトで利用できるライブラリを教えて"],
  "files.drive.root.byName.get": ["Look up park.txt by name in the root of my OneDrive", "En la raíz de OneDrive busca por nombre park.txt", "OneDrive直下のファイル名park.txtを完全一致で検索"],
};

for (const [owner, en, es, ja] of [
  ["teams", "team", "equipo", "チーム"],
  ["shared", "group", "grupo", "グループ"],
  ["sharepoint", "SharePoint site", "sitio de SharePoint", "SharePointサイト"],
]) {
  examples['files.' + owner + '.browse'] = ['Browse the root of the ' + en + ' library', 'Explora la raíz de la biblioteca del ' + es, ja + 'のライブラリ直下を探索'];
  examples['files.' + owner + '.children'] = ['List files inside this ' + en + ' folder', 'Ver subcarpetas de esta carpeta del ' + es, ja + 'のフォルダー内を一覧で表示'];
  examples['files.' + owner + '.get'] = ['Check the size of this ' + en + ' file', 'Consulta el tamaño del archivo del ' + es, ja + 'のこのファイルのサイズは？'];
}

for (const [op, tasks] of Object.entries(examples)) {
  test("Read evidence preserves active and inactive selection for " + op, async () => {
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      const task = tasks[i];
      for (const state of ["on", "off", "hidden"]) {
        const grant = {
          rights: rights.filter(r => state === "on" || r.id !== op),
          eligible: rights.filter(r => state !== "hidden" || r.id !== op)
            .map(r => ({ ...r, status: r.id === op ? state : "on" })),
          rev: "test", recheck() {}, dispatch() { assert.fail("Unexpected workload access"); },
        };
        const result = await discovery.discover(grant, { task, locale }, {}).catch(error => {
          if (state === "hidden" && error.code === "unavailable") return "";
          throw error;
        });
        const first = result.split("\n")[1] ?? "";
        assert.doesNotMatch(result, /intentId/, task);
        if (state === "on" && op.startsWith("excel.drive.")) {
          const detail = await discovery.discover(grant, { op, locale }, {});
          if (op === "excel.drive.range") assert.match(detail, /A1.*100.*100.*2500.*(?:formulas|fórmulas|数式)/);
          assert.match(detail, /Files\.ReadWrite/);
          assert.match(detail, /temporary session|sesión temporal|一時セッション/);
          assert.match(detail, /files\.drive\.root\.children\.list/);
          assert.doesNotMatch(detail, /files\.drive\.root\.byName/);
        }
        if (state === "on") assert.equal(first.split("(")[0], op, task);
        else if (state === "off") {
          assert.equal(first.split(" ")[0], op, task);
          assert.match(first, / off$/, task);
          assert.ok(!result.includes(op + "("), task);
        } else {
          // Neither prerequisites nor siblings are a substitute. This also
          // covers duplicate result schemas with different access scopes.
          assert.doesNotMatch(result, /\w+\.\w+|\(.*\) -> /, task);
        }
      }
    }
  });
}

// Interpreting a conflict cannot depend on which of the two rights happens
// to be selected, or even visible. No lexical runner-up or reconnection.
const declined = [
  ["excel.drive.range", "excel.drive.worksheets", "Show the FY24 workbook in the file list", "Muestra el libro Q3 en la lista de archivos", "ファイル一覧で選択したブックFY24を表示"],
  ["excel.drive.worksheets", "excel.drive.tables", "Get sheets and tables from the listed Excel workbook", "Ver hojas y tablas del libro de la lista de archivos", "ファイル一覧で選択したブックのシートとテーブルを表示"],
  ["excel.drive.range", "excel.drive.worksheet", "Read A1:Z100 from the listed workbook", "Leer A1:B120 del libro de la lista de archivos", "ファイル一覧のブックのA1:C200の値を確認"],
  ["excel.drive.range", "excel.drive.table", "Read the table range in this Excel workbook from the file list", "Muestra el rango de la tabla del libro Excel de la lista de archivos", "ファイル一覧から選択したExcelブックのテーブル範囲を表示"],
  ["excel.drive.range", "excel.drive.tables", "Read table cells D4:E6 in the listed workbook", "Valores de B2:C6 de la tabla del libro de la lista de archivos", "ファイル一覧で選んだブックのテーブルのセル範囲B2:C6を確認"],
  ["teams.chatMessages", "teams.posts", "Show messages in a Teams chat or channel", "Mensajes del chat o del canal de Teams", "Teamsのチャットまたはチャネルのメッセージ一覧"],
  ["meetings.transcripts.list", "meetings.recordings.list", "Show transcripts and recordings for my meeting", "Grabaciones y transcripciones de la reunión", "会議の録画と文字起こしを一覧にして"],
  ["meetings.webinars.presenters", "meetings.townhalls.presenters", "Who presents at the webinar or town hall?", "Ponentes del seminario web y la asamblea general", "ウェビナーとタウンホールの登壇者は誰？"],
  ["meetings.recordings.list", "meetings.recordings.get", "Play the meeting recording", "Descarga la grabación de la reunión", "会議の録画を再生して"],
];

for (const [a, b, ...phrases] of declined) {
  test("declined read has no lexical fallback for " + a + " or " + b, async () => {
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      const task = phrases[i];
      for (const target of [a, b]) {
        for (const state of ["on", "off", "hidden"]) {
          const grant = {
            rights: rights.filter(r => state === "on" || r.id !== target),
            eligible: rights.filter(r => state !== "hidden" || r.id !== target)
              .map(r => ({ ...r, status: r.id === target ? state : "on" })),
            rev: "test", recheck() {}, dispatch() { assert.fail("Unexpected workload access"); },
          };
          const result = await discovery.discover(grant, { task, locale }, {}).catch(error => {
            assert.equal(error.code, "unavailable");
            return "";
          });
          if (result) assert.match(result, /^rev test\n(?:Clarify|Aclara|アクセスを変更する前に)[^\n]*$/, task);
        }
      }
    }
  });
}
