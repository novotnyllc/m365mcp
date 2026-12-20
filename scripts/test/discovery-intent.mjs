import assert from "node:assert/strict";
import { extraReads, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { operations } from "@m365mcp/graph/src/catalog.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

// Hand-authored requests, kept separate from catalog metadata and exact-label checks.
const cases = [
  ["calendar.personal.view","What's on my calendar next week?","¿Qué tengo en la agenda la próxima semana?","来週の予定を教えて"],
  ["calendar.personal.namedView","Show tomorrow on my other calendar","Mira mañana en mi otro calendario","別のカレンダーの明日の予定は？"],
  ["calendar.personal.instances","Which dates does this repeating appointment fall on?","¿Cuándo se repite esta cita periódica?","この定期的な予定は何日にある？"],
  ["calendar.availability.schedule","When are we both free?","¿Cuándo estamos los dos libres?","二人とも空いている時間は？"],
  ["calendar.shared.calendars","Which calendars are shared with me?","¿Qué calendarios me han compartido?","共有されているカレンダーはどれ？"],
  ["excel.worksheets.list","What tabs does this workbook have?","¿Qué pestañas hay en el libro?","このブックのシート名を教えて"],
  ["files.drive.item.versions.list","Can I see older versions of this file?","Muéstrame las versiones anteriores del archivo","ファイルの以前のバージョンが見たい"],
  ["files.drive.item.children.list","What's inside this OneDrive folder?","¿Qué hay en esta carpeta de OneDrive?","OneDriveのこのフォルダの中身は？"],
  ["files.document.docx","Extract the words in this Word document","Extrae el texto del documento de Word","Word文書からテキストを取り出して"],
  ["files.textRange","Read just the first few bytes of this file","Lee los primeros bytes del archivo","ファイルの最初の数バイトを読んで"],
  ["mail.children","What folders sit below this inbox folder?","¿Qué subcarpetas cuelgan de esta carpeta de correo?","このメールフォルダの下には何がある？"],
  ["mail.settings.hours","Which hours am I working according to Outlook?","¿Qué horario laboral tengo en Outlook?","Outlook上の勤務時間は？"],
  ["mail.notes.list","Show me my saved Outlook notes","Enséñame mis notas de Outlook","Outlookのメモを並べて"],
  ["mail.attachments.inFolder","Look at attachments to a message inside this mail folder","Consulta los adjuntos de un correo de esta carpeta","このフォルダ内のメールの添付ファイルを確認"],
  ["mail.folders.createChild","Make a new folder under this mail folder","Crea una subcarpeta dentro de esta carpeta de correo","このメールフォルダの下にフォルダを作って"],
  ["mail.categories.recolor","Switch this Outlook category to blue","Cambia el color de esta categoría de Outlook a azul","Outlookの分類の色を青に変えて"],
  ["mail.recall","Try to take back the email I just sent","Intenta recuperar el correo que acabo de enviar","送ったメールを取り消して"],
  ["mail.createReply","Draft a response to her email","Prepara una respuesta a su correo","彼女のメールに返信の下書きを書いて"],
  ["mail.editDraft","Revise my unfinished draft","Corrige mi borrador","下書きを修正して"],
  ["meetings.transcripts.content","Read the transcript of our meeting","Quiero leer la transcripción de la reunión","会議の文字起こしの本文を読んで"],
  ["meetings.attendance.records","Who joined and for how long?","¿Quién asistió y cuánto tiempo estuvo?","参加者ごとの滞在時間を知りたい"],
  ["meetings.online.find","Find the meeting from its join link","Busca la reunión por el enlace para unirse","参加リンクから会議を探して"],
  ["onenote.groupSections","What sections belong to this OneNote section group?","¿Qué secciones hay en este grupo de OneNote?","OneNoteのこのグループ内のセクションは？"],
  ["onenote.pages","Which pages are in the OneNote section?","¿Qué páginas tiene la sección de OneNote?","OneNoteのセクション内のページを教えて"],
  ["people.reporting.manager","Who do I report to?","¿Quién es mi jefe?","私の上司は誰？"],
  ["people.contacts.inFolder","Which contacts are in this folder?","¿Qué contactos hay en esta carpeta?","このフォルダの連絡先を見せて"],
  ["people.profile.languages","Which languages are on my profile?","¿Qué idiomas figuran en mi perfil?","自分のプロフィールにある言語は？"],
  ["sharepoint.sites.followed","Which SharePoint sites do I follow?","¿Qué sitios sigo en SharePoint?","SharePointでフォロー中のサイトは？"],
  ["sharepoint.pages.templates","Which page templates can I use in SharePoint?","¿Qué plantillas de página hay en SharePoint?","SharePointのページテンプレートはどれ？"],
  ["tasks.todo.references","What links are attached to my To Do task?","¿Qué enlaces tiene mi tarea de To Do?","To Doのタスクについたリンクを見たい"],
  ["tasks.planner.bucketTasks","What's in this Planner bucket?","¿Qué tareas hay en este depósito de Planner?","Plannerのバケット内のタスクは？"],
  ["tasks.planner.assigned","Which Planner tasks are assigned to me?","¿Qué tareas me han asignado en Planner?","Plannerで自分に割り当てられたタスクは？"],
  ["tasks.planner.history","How has this Planner task changed?","¿Qué cambios tuvo la tarea en Planner?","Plannerタスクの変更履歴を見せて"],
  ["tasks.todo.createTask","Put a new task on my To Do list","Añade una tarea a mi lista de To Do","To Doのリストにタスクを追加して"],
  ["tasks.todo.checkStep","Tick this step in To Do","Marca este paso en To Do","To Doのステップにチェックを入れて"],
  ["tasks.todo.deleteTask","Remove that task from To Do","Borra esa tarea de To Do","To Doのタスクを削除して"],
  ["tasks.todo.renameStep","Change the name of this To Do step","Cambia el nombre del paso de To Do","To Doのステップの名前を変えて"],
  ["tasks.planner.completeTask","Mark my Planner task as done","Da por terminada mi tarea de Planner","Plannerのタスクを完了にして"],
  ["tasks.planner.renameBucket","Give this Planner bucket a new name","Renombra el depósito de Planner","Plannerのバケット名を変更して"],
  ["tasks.planner.postComment","Leave a comment on the Planner task","Deja un comentario en la tarea de Planner","Plannerタスクにコメントを投稿して"],
  ["teams.allChannelMembers","Who has inherited access to the channel?","¿Quién tiene acceso heredado al canal?","チャネルの間接メンバーは誰？"],
  ["teams.chatMessages","What's been said in this Teams chat?","¿Qué se dijo en este chat de Teams?","Teamsのチャットのやり取りを見せて"],
  ["teams.replies","What responses did this channel post get?","¿Qué respuestas recibió la publicación en el canal?","チャネルの投稿への返信を読みたい"],
  ["teams.presence","Is Pat online in Teams?","¿Está Pat disponible en Teams?","TeamsでPatはオンライン？"],
  ["teams.postChannel","Publish an update in the channel","Publica una novedad en el canal","チャネルにお知らせを投稿して"],
  ["teams.mentionChat","Mention Pat in this chat","Menciona a Pat en este chat","チャットでPatをメンションして"],
  ["teams.forwardReply","Forward the channel reply to a chat","Reenvía la respuesta del canal a un chat","チャネルの返信をチャットに転送して"],
  ["teams.unreactPost","Remove my reaction from that channel post","Quita mi reacción de la publicación del canal","チャネル投稿のリアクションを取り消して"],
  ["teams.quoteChat","Quote that chat message","Cita el mensaje del chat","チャットのメッセージを引用して"],
];

export async function intentReport() {
  const selection = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const catalog = new Map([...operations, ...[...extraReads, ...extraChanges].map(c => c.operation)].map(a => [a.op, a]));
  const report = {};
  for (const [index, locale] of ["en", "es", "ja"].entries()) {
    const stats = report[locale] = { total: cases.length, misses: [], offMisses: [], wrongEffect: [], wrongAdvice: [] };
    for (const row of cases) {
      const [op] = row;
      const action = catalog.get(op);
      assert.ok(action, op);
      for (const state of ["on", "off", "hidden"]) {
        const rights = selection.rights.filter(r => state === "on" || r.id !== action.right);
        const grant = {
          rights, rev: "x".repeat(43), recheck() {}, dispatch() { assert.fail("unexpected workload"); },
          eligible: selection.rights.filter(r => state !== "hidden" || r.id !== action.right)
            .map(r => ({ ...r, status: r.id === action.right ? state : "on" })),
        };
        let lines = [];
        try {
          const response = await selection.discovery.discover(grant, { task: row[index + 1], locale }, {});
          assert.ok(Buffer.byteLength(response) <= 3440);
          lines = response.split("\n").slice(1);
        } catch (error) { assert.equal(error.code, "unavailable"); }
        const ids = lines.map(line => line.split("(")[0]).filter(id => catalog.has(id));
        if (state === "on") {
          if (!ids.slice(0, 3).includes(op)) stats.misses.push([op, ...ids]);
          if (ids.length && (action.effect === "read") !== (catalog.get(ids[0]).effect === "read")) stats.wrongEffect.push(op);
        } else {
          assert.ok(ids.every(id => catalog.get(id).right !== action.right));
          if (state === "hidden") assert.ok(!lines.some(line => line.startsWith(action.right + " ")));
          if (state === "off" && !(lines[0]?.startsWith(action.right + " ") && lines[0].endsWith(" off") && !ids.length)) {
            stats.offMisses.push(op);
            if (lines[0]?.endsWith(" off")) stats.wrongAdvice.push(op);
          }
        }
      }
    }
  }
  return report;
}

if (import.meta.main) console.log(JSON.stringify(await intentReport()));
