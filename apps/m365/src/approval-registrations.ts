import { filingApproval, filingAction } from "./approval-mail-filing.ts";
import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import { changes as mail, disableRule } from "@m365mcp/graph/src/changes/mail.ts";
import { actions, copy, draftActions } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { plannerAction, plannerApproval } from "./approval-planner.ts";
import { changes as tasks } from "@m365mcp/graph/src/changes/tasks.ts";
import { teamsApproval } from "./approval-teams.ts";
import { changes as teams, unreadAfter } from "@m365mcp/graph/src/changes/teams.ts";
import { changes as calendar, reminderChanges } from "@m365mcp/graph/src/changes/calendar.ts";
import { calendarApproval } from "./approval-calendar.ts";
import { changes as notes } from "@m365mcp/graph/src/changes/onenote.ts";
import { notesApproval } from "./approval-onenote.ts";
import { changes as people } from "@m365mcp/graph/src/changes/people.ts";
import { peopleApproval } from "./approval-people.ts";
import { changes as sites } from "@m365mcp/graph/src/changes/sharepoint.ts";
import { siteApproval } from "./approval-sharepoint.ts";
import { createRootWorkbook } from "@m365mcp/graph/src/changes/documents-xlsx.ts";
import { changes as documents, homeChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { changes as excel } from "@m365mcp/graph/src/changes/excel.ts";
import { changes as meetings } from "@m365mcp/graph/src/changes/meetings.ts";
import { meetingApproval } from "./approval-meetings.ts";
import { excelApproval } from "./approval-excel.ts";
import { documentApproval } from "./approval-documents.ts";
import type { ApprovedChange } from "./effects.ts";

type Wording = {
  button: [en: string, es: string, ja: string];
  consequence: [es: string, ja: string];
  verify: [es: string, ja: string];
};

const renameTask: Wording = {
  button: ["Rename task", "Cambiar título", "タスク名を変更"],
  consequence: ["Se cambiará el título de esta tarea.", "このタスクのタイトルを変更します。"],
  verify: ["el título de la tarea", "タスクのタイトル"],
};
const completeTask: Wording = {
  button: ["Complete task", "Completar tarea", "タスクを完了"],
  consequence: ["La tarea se marcará como completada. Si es periódica, podría crearse la siguiente.",
    "タスクを完了にします。繰り返しタスクの場合は次回分が作成されることがあります。"],
  verify: ["si la tarea está completada y si se creó la siguiente", "元のタスクの完了状態と次回分の有無"],
};
const deleteTask = {
  button: ["Delete task", "Eliminar tarea", "タスクを削除"],
  verify: ["si la tarea sigue en su ubicación original", "元の場所にタスクが残っているか"],
} satisfies Omit<Wording, "consequence">;

const unsent = {
  consequence: ["Se guardará en Outlook un borrador sin enviar. Se muestran todos los destinatarios y la cita completa en texto sin formato. Sin adjuntos ni Cco. Outlook puede modificar el texto o los destinatarios al crear el borrador. Revísalo antes de enviarlo.",
    "未送信の下書きを Outlook に保存します。宛先とプレーンテキストの引用をすべて表示しています。添付ファイルと Bcc はありません。下書き作成時に Outlook が本文や宛先を変更する場合があります。送信前にご確認ください。"],
  verify: ["si ya existe un borrador, incluso con otro texto o destinatarios", "本文や宛先が異なるものも含め、下書きがすでに存在するか"],
} satisfies Omit<Wording, "button">;

const text = new Map<string, Wording>([
  ["mail.createReplyAll", { ...unsent, button: ["Save reply-all draft", "Guardar borrador de respuesta a todos", "全員への返信の下書きを保存"] }],
  ["mail.createForward", { ...unsent, button: ["Save forward draft", "Guardar borrador de reenvío", "転送の下書きを保存"] }],
  ["mail.copy", {
    button: ["Copy message", "Copiar mensaje", "メッセージをコピー"],
    consequence: ["Se pedirá a Outlook que copie el mensaje y conserve el original. La copia puede incluir adjuntos, imágenes insertadas y cambios posteriores a la última comprobación. Quienes tengan acceso a la carpeta de destino podrán verla. Solo se comprueban los metadatos. No se verifican el cuerpo ni los adjuntos.",
      "元のメッセージを残してコピーするよう Outlook に依頼します。添付ファイル、本文内の画像、最終確認後の変更もコピーされる場合があります。コピー先フォルダーにアクセスできる人はコピーを閲覧できます。確認するのはメタデータのみで、本文や添付ファイルは検証しません。"],
    verify: ["el cuerpo, los adjuntos y las imágenes insertadas en ambas carpetas para evitar duplicados", "重複を避けるため、両方のフォルダーで本文、添付ファイル、本文内の画像"],
  }],
  ["mail.rules.disable", {
    button: ["Disable rule", "Desactivar regla", "ルールを無効にする"],
    consequence: ["Esta regla de la bandeja de entrada dejará de aplicarse a los mensajes nuevos. Esto puede interrumpir la clasificación automática, las alertas o el reenvío. Las acciones anteriores se conservarán.",
      "今後届くメールにこの受信トレイのルールを適用しません。自動振り分け、通知、転送が停止する場合があります。実行済みの処理は取り消されません。"],
    verify: ["si esta regla está desactivada", "このルールが無効になっているか"],
  }],
  ["mail.recall", {
    button: ["Request recall", "Solicitar recuperación", "取り消しを依頼"],
    consequence: ["Se solicitará la recuperación del mensaje enviado a estos destinatarios. Es posible que se les notifique y que conserven el mensaje.",
      "表示された宛先に送信したメッセージの取り消しを依頼します。受信者に通知が届いたり、メッセージが残ったりすることがあります。"],
    verify: ["el informe de recuperación del mensaje", "メッセージ取り消しレポート"],
  }],
  ["mail.unsubscribe", {
    button: ["Send request and move to Deleted Items", "Enviar solicitud y mover a Elementos eliminados", "配信停止依頼を送信して削除済みアイテムに移動"],
    consequence: ["Se enviará una solicitud de baja desde tu cuenta y el mensaje se moverá a Elementos eliminados. El remitente controla los envíos futuros.",
      "あなたのアカウントから配信停止を依頼するメールを送信し、このメッセージを削除済みアイテムに移動します。配信を停止するかどうかは送信者が決めます。"],
    verify: ["Elementos enviados y Elementos eliminados, y confirma la baja con el remitente", "送信済みアイテムと削除済みアイテムを確認し、送信者に配信停止の状況"],
  }],
  ["mail.folders.markRead", {
    button: ["Mark all as read", "Marcar todo como leído", "すべて既読にする"],
    consequence: ["Todos los mensajes que haya en la carpeta al procesar la solicitud se marcarán como leídos, incluidos los recién llegados. No se enviarán confirmaciones de lectura.",
      "処理時点でこのフォルダーにある全メッセージを、新着分も含めて既読にします。開封確認は送信しません。"],
    verify: ["la carpeta y el estado de la operación", "フォルダーと処理状況"],
  }],
  ["mail.folders.create", {
    button: ["Create folder", "Crear carpeta", "フォルダーを作成"],
    consequence: ["Se creará una carpeta de nivel superior. Quienes tengan acceso a esa parte del buzón podrán verla.",
      "最上位にフォルダーを作成します。メールボックスのこの場所にアクセスできる人に表示されます。"],
    verify: ["si ya hay una carpeta de nivel superior con este nombre", "最上位に同名のフォルダーがあるか"],
  }],
  ["mail.folders.createChild", {
    button: ["Create subfolder", "Crear subcarpeta", "サブフォルダーを作成"],
    consequence: ["Se creará una subcarpeta aquí. Quienes tengan acceso a ella verán su nombre.",
      "ここにサブフォルダーを作成します。アクセスできる人に名前が表示されます。"],
    verify: ["si ya hay una subcarpeta con este nombre en la carpeta elegida", "選択したフォルダーに同名のサブフォルダーがあるか"],
  }],
  ["mail.folders.rename", {
    button: ["Rename folder", "Cambiar nombre de carpeta", "フォルダー名を変更"],
    consequence: ["Quienes tengan acceso a la carpeta verán el nuevo nombre. Podría perderse otro cambio de nombre simultáneo.",
      "フォルダーにアクセスできる人に新しい名前が表示されます。同時に行われた名前の変更が失われる場合があります。"],
    verify: ["el nombre de la carpeta elegida", "対象のフォルダー名"],
  }],
  ["mail.categories.create", {
    button: ["Create category", "Crear categoría", "分類項目を作成"],
    consequence: ["Se agregarán este nombre y color a tus categorías de Outlook. El nombre no se podrá editar después.",
      "Outlook の分類項目にこの名前と色を追加します。後から名前を変更することはできません。"],
    verify: ["si ya existe una categoría con este nombre y color", "同じ名前と色の分類項目があるか"],
  }],
  ["mail.categories.recolor", {
    button: ["Change category color", "Cambiar color de categoría", "分類色を変更"],
    consequence: ["El color de esta categoría cambiará en todo Outlook. Podría perderse un cambio de color simultáneo.",
      "Outlook 全体で分類色を変更します。同時に行われた色の変更が失われる場合があります。"],
    verify: ["el color actual de la categoría", "現在の分類色"],
  }],
  ["mail.notes.rename", {
    button: ["Rename note", "Cambiar título de nota", "メモのタイトルを変更"],
    consequence: ["Quienes tengan acceso a la nota verán el nuevo título. Podría perderse otro cambio de título simultáneo.",
      "メモにアクセスできる人に新しいタイトルが表示されます。同時に行われたタイトルの変更が失われる場合があります。"],
    verify: ["el título actual de la nota", "現在のメモのタイトル"],
  }],
  ["mail.messages.organize", {
    button: ["Update categories or flag", "Cambiar categorías o marca", "分類やフラグを変更"],
    consequence: ["Se reemplazarán las categorías o la marca indicadas. Quienes tengan acceso al mensaje podrán ver los cambios. Podrían perderse cambios simultáneos.",
      "指定した分類項目やフラグを置き換えます。メッセージにアクセスできる人に表示されます。同時に行われた変更が失われる場合があります。"],
    verify: ["las categorías y la marca del mensaje", "メッセージの分類項目とフラグ"],
  }],
  ["tasks.todo.createList", {
    button: ["Create list", "Crear lista", "リストを作成"],
    consequence: ["Se creará una lista en tu cuenta de To Do. No se añadirán tareas ni se enviarán invitaciones para compartirla.",
      "自分の To Do アカウントにリストを 1 件作成します。タスクは追加せず、共有の招待も送信しません。"],
    verify: ["si ya hay una lista con este nombre", "同じ名前のリストがあるか"],
  }],
  ["tasks.todo.renameList", {
    button: ["Rename list", "Cambiar nombre de lista", "リスト名を変更"],
    consequence: ["Se cambiará el nombre de esta lista.", "このリストの名前を変更します。"],
    verify: ["el nombre de la lista", "リスト名"],
  }],
  ["tasks.todo.createTask", {
    button: ["Add task", "Agregar tarea", "タスクを追加"],
    consequence: ["Se agregará una tarea a esta lista.", "このリストにタスクを 1 件追加します。"],
    verify: ["si ya hay una tarea con este título en la lista", "リストに同じタイトルのタスクがあるか"],
  }],
  ["tasks.todo.renameTask", renameTask],
  ["tasks.todo.completeTask", completeTask],
  ["tasks.todo.deleteTask", {
    ...deleteTask,
    consequence: ["Se eliminará la tarea para toda la lista. Se perderá el acceso a sus pasos y adjuntos.",
      "全員のリストからタスクを削除します。ステップと添付ファイルにもアクセスできなくなります。"],
  }],
  ["tasks.todo.addStep", {
    button: ["Add step", "Agregar paso", "ステップを追加"],
    consequence: ["Se agregará un paso a esta tarea.", "このタスクにステップを 1 件追加します。"],
    verify: ["si la tarea ya contiene este paso", "タスクに同じステップがあるか"],
  }],
  ["tasks.todo.renameStep", {
    button: ["Rename step", "Cambiar nombre del paso", "ステップ名を変更"],
    consequence: ["Se cambiará el nombre de este paso sin modificar su marca.", "チェック状態を保ったままステップ名を変更します。"],
    verify: ["el nombre del paso en la tarea original", "元のタスクのステップ名"],
  }],
  ["tasks.todo.checkStep", {
    button: ["Update check mark", "Actualizar marca", "チェック状態を更新"],
    consequence: ["El paso quedará marcado o desmarcado según se indica arriba.", "上記のとおりステップのチェック状態を変更します。"],
    verify: ["si el paso está marcado en la tarea original", "元のタスクのチェック状態"],
  }],
  ["tasks.todo.deleteStep", {
    button: ["Delete step", "Eliminar paso", "ステップを削除"],
    consequence: ["Se eliminará el paso para toda la lista.", "リストの全員に対してこのステップを削除します。"],
    verify: ["si la tarea original aún contiene el paso", "元のタスクにステップが残っているか"],
  }],
  ["tasks.planner.createTask", {
    button: ["Add task", "Agregar tarea", "タスクを追加"],
    consequence: ["Se agregará una tarea a este plan sin asignarla a nadie.", "このプランにタスクを 1 件追加します。担当者は指定しません。"],
    verify: ["si ya hay una tarea con este título en el plan elegido", "対象のプランに同じタイトルのタスクがあるか"],
  }],
  ["tasks.planner.createBucket", {
    button: ["Add bucket", "Agregar depósito", "バケットを追加"],
    consequence: ["Se agregará un depósito a este plan sin mover ninguna tarea.", "このプランにバケットを 1 件追加します。タスクは移動しません。"],
    verify: ["si ya hay un depósito con este nombre en el plan elegido", "対象のプランに同じ名前のバケットがあるか"],
  }],
  ["tasks.planner.renamePlan", {
    button: ["Rename plan", "Cambiar nombre del plan", "プラン名を変更"],
    consequence: ["Se cambiará el nombre del plan.", "このプランの名前を変更します。"],
    verify: ["el título del plan", "プラン名"],
  }],
  ["tasks.planner.renameBucket", {
    button: ["Rename bucket", "Cambiar nombre del depósito", "バケット名を変更"],
    consequence: ["Se cambiará el nombre del depósito en el panel del plan.", "プランのボード上のバケット名を変更します。"],
    verify: ["el nombre del depósito en el panel", "ボード上のバケット名"],
  }],
  ["tasks.planner.addStep", {
    button: ["Add checklist step", "Agregar paso a la lista de comprobación", "チェックリストに項目を追加"],
    consequence: ["Se agregará un paso sin marcar a la lista de comprobación de esta tarea. Planner puede cambiar el orden de los pasos.",
      "このタスクのチェックリストに未完了の項目を 1 件追加します。Planner が項目の順序を変更する場合があります。"],
    verify: ["si la lista de comprobación de la tarea ya contiene este paso", "タスクのチェックリストに同じ項目があるか"],
  }],
  ["tasks.planner.postComment", {
    button: ["Post comment", "Publicar comentario", "コメントを投稿"],
    consequence: ["Se publicará este comentario en tu nombre en la tarea seleccionada de Planner.",
      "選択した Planner タスクにあなたの名前でコメントを投稿します。"],
    verify: ["si el comentario ya aparece en la tarea", "タスクに同じコメントがあるか"],
  }],
  ["tasks.planner.renameTask", renameTask],
  ["tasks.planner.completeTask", {
    ...completeTask,
    consequence: ["La tarea quedará completada al 100 % para todos los asignados. Si es periódica, podría crearse la siguiente.",
      "全担当者のタスク進捗率を 100% にします。繰り返しタスクの場合は次回分が作成されることがあります。"],
  }],
  ["tasks.planner.deleteTask", {
    ...deleteTask,
    consequence: ["Se eliminarán la tarea, sus asignaciones y su lista de comprobación para todo el plan.",
      "プランからタスクと担当者の割り当て、チェックリストを削除します。"],
  }],
]);

// Only the reviewed instance can use an action's translated instructions.
export function approvedChange(change: ChangeContract): ApprovedChange {
  if (plannerAction(change.right.id)) return plannerApproval(change);
  if (filingAction(change.right.id)) return filingApproval(change);
  if (meetings.includes(change)) return meetingApproval(change);
  if (excel.includes(change)) return excelApproval(change);
  if (documents.includes(change) || homeChanges.includes(change) || change === createRootWorkbook) return documentApproval(change);
  if (people.includes(change)) return peopleApproval(change);
  if (sites.includes(change)) return siteApproval(change);
  if (notes.includes(change)) return notesApproval(change);
  if (calendar.includes(change) || reminderChanges.includes(change)) return calendarApproval(change);
  if (teams.includes(change) || change === unreadAfter) return teamsApproval(change);
  const task = tasks.includes(change);
  const shared = task && change.operation.op !== "tasks.todo.createList";
  if (!task && change !== copy && change !== disableRule && !mail.includes(change) && !draftActions.includes(change) && !actions.some(action => action === change)) throw new Error("Unreviewed change");
  const wording = text.get(change.operation.op);
  if (!wording) throw new Error("Missing approval text");
  const { button: [en, es, ja], consequence, verify } = wording;
  const service = change.operation.source;
  const plan = service === "Planner";
  return {
    change, scope: shared ? "shared" : "personal", submitLabel: { en, es, ja },
    translations: {
      es: {
        consequence: shared ? consequence[0] + " Quienes tengan acceso " + (plan ? "al plan" : "a la lista") +
          " podrán ver el cambio y recibir notificaciones." : consequence[0],
        changed: `Revisa la versión actual en ${service} antes de solicitar otra aprobación.`,
        reconcile: `Comprueba en ${service} ${verify[0]}. No repitas el cambio si el resultado sigue siendo incierto.`,
      },
      ja: {
        consequence: shared ? consequence[1] + (plan ? "プラン" : "リスト") +
          "にアクセスできる人に変更が表示され、通知が届くことがあります。" : consequence[1],
        changed: `${service} で最新の状態を確認してから、改めて承認を依頼してください。`,
        reconcile: `${service} で${verify[1]}を確認してください。結果が不明な間は操作を繰り返さないでください。`,
      },
    },
  };
}
