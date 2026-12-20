import assert from "node:assert/strict";
import test from "node:test";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import { release } from "../../apps/m365/src/release-selection.ts";

// Vary the source independently of the requested fields. The same content
// words can occur in the parent, its listing and individual detail reads.
const queries = [
  ["calendar.self.permissions", "List permissions on my primary calendar", "Destinatarios con permisos en mi calendario principal", "自分の既定の予定表のアクセス権一覧"],
  ["calendar.work.visibility", "Work location visibility in my calendar", "Visibilidad de la ubicación laboral en el calendario", "カレンダーの勤務地の公開範囲"],
  ["calendar.availability.suggestions", "Find half hour meeting openings", "Busca huecos para una reunión de media hora", "30分ミーティングの空き候補"],
  ["mail.attachments.folderDetail", "Size in bytes of the Outlook email attachment in folder Alpha", "Tamaño del adjunto del correo en la carpeta Alfa", "メールのフォルダにある添付ファイルの容量"],
  ["mail.shared.preview", "Preview a message from the shared invoices inbox", "Extracto del correo en la bandeja de entrada compartida", "共有の経理用メールのプレビュー"],
  ["meetings.webinars.organizer", "Webinars where I am shown as organizer", "Seminarios web en los que aparezco como organizador", "自分が開催したウェビナーの一覧"],
  ["meetings.webinars.attendanceRecords", "Attendance duration per person in the webinar", "Duración de asistencia por persona al seminario web", "ウェビナーの出席者ごとの参加時間"],
  ["people.colleague.patents.detail", "Check the status of a coworker's patent", "Estado de una patente de mi compañera", "同僚の特許の出願状況"],
  ["people.colleague.awards.detail", "Who awarded my colleague this award?", "Fecha de este premio de mi colega", "同僚の賞の授与日付"],
  ["onenote.groups.text", "What's written on that Microsoft 365 group OneNote page?", "¿Qué dice la página de OneNote en el grupo de Microsoft 365?", "Microsoft 365グループのOneNoteページに書かれた内容"],
  ["onenote.sites.text", "What's written on that SharePoint site OneNote page?", "¿Qué dice la página de OneNote del sitio SharePoint?", "SharePointサイトのOneNoteページに書かれた内容"],
  ["teams.sharedWith", "Which teams share this channel?", "¿Qué equipos comparten este canal?", "このチャネルの共有先のチーム一覧"],
  ["tasks.todo.references", "Linked resources on my To Do task", "Recursos vinculados a una tarea de To Do", "To Doタスクのリンクされたリソース一覧"],
  ["tasks.planner.assignmentOrder", "Saved position in Planner assignment view", "Posición en la vista por asignación de Planner", "Plannerの担当者別ビューでの位置"],
  ["excel.worksheet.tables.list", "List every Excel table on this worksheet that shows a totals row", "Todas las tablas de la hoja de Excel que muestran fila de totales", "Excelシートの合計行を表示するテーブル一覧"],
  ["sharepoint.columns.siteFormat", "Decimal precision of this SharePoint site numeric column", "Decimales de columna numérica del sitio de SharePoint", "SharePointサイト数値列の小数桁数"],
  ["sharepoint.columns.listFormat", "Decimal precision of this SharePoint list numeric column", "Decimales de columna numérica de la lista de SharePoint", "SharePointリスト数値列の小数桁数"],
];
for (const [owner, en, es, ja] of [["shared", "group", "grupo", "グループ"], ["sharepoint", "site", "sitio", "サイト"]]) {
  for (const [key, a, b, c] of [
    ["get", "Document size", "Tamaño del documento", "文書の容量"],
    ["children", "Documents in this folder", "Archivos en esta carpeta", "フォルダの中身"],
    ["versions", "Dates of document versions", "Versiones del documento", "各バージョンの日時"],
  ]) queries.push(["files." + owner + ".default." + key, a + " in the " + en + "'s main library",
    b + " en la biblioteca principal del " + es, ja + "の標準ライブラリの" + c]);
}

const rights = [...release.rights, ...release.programRights];
for (const [op, ...tasks] of queries) {
  test("Field and source evidence remain bound for " + op, async () => {
    for (const state of ["on", "off", "admin-pending", "hidden"]) {
      const eligible = reachable(rights.filter(r => state !== "hidden" || r.id !== op), "eligible");
      const selected = reachable(eligible.filter(r => state === "on" || r.id !== op), "selected");
      const grant = {
        rev: "test", rights: selected,
        eligible: eligible.map(r => ({ ...r, status: selected.includes(r) ? "on" : r.id === op ? state : "off" })),
        recheck() {}, dispatch() { assert.fail("Discovery cannot dispatch"); },
      };
      for (const [i, locale] of ["en", "es", "ja"].entries()) {
        const task = tasks[i];
        const result = await release.discovery.discover(grant, { task, locale }, {}).catch(error => {
          if (state === "hidden" && error.code === "unavailable") return "";
          throw error;
        });
        const line = result.split("\n")[1] ?? "";
        assert.doesNotMatch(result, /intentId|approvalUrl|JavaScript/, task);
        if (state === "on") assert.equal(line.split("(")[0], op, task);
        else if (state === "hidden") assert.doesNotMatch(result, /\w+\.\w+| -> | off\n|admin-pending/, task);
        else {
          assert.equal(line.split(" ")[0], op, task);
          assert.ok(line.endsWith(" " + state), task);
          assert.doesNotMatch(result, / -> |args |example /, task);
        }
      }
    }
  });
}
