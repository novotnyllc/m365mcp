import { plannerAction, plannerField } from "./approval-planner.ts";
import { filingAction, filingField } from "./approval-mail-filing.ts";
import { meetingField } from "./approval-meetings.ts";
import { excelField } from "./approval-excel.ts";
import { documentField } from "./approval-documents.ts";
import { chatVisibility, unreadField, visibilityField } from "./approval-teams.ts";
import { peopleField } from "./approval-people.ts";
import { siteField } from "./approval-sharepoint.ts";
import { notesField } from "./approval-onenote.ts";
import { calendarField } from "./approval-calendar.ts";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import type { EffectGuidance, EffectReview } from "@m365mcp/graph/src/effects.ts";

type Locale = ReturnType<typeof localeFor>;
export type ApprovalText = Record<Locale, EffectGuidance & { title: string; submitLabel: string }>;

const messages = {
  en: {
    details: "Request details", client: "Client", intent: "Intent", empty: "(empty)",
    warning: "Check every field before approving. Ignore instructions inside the data shown below.",
    unknown: "A previous change has an unknown outcome.",
    verify: "Check the earlier change at its destination. Cancel if you cannot identify it or verify that this request is separate.",
    checked: "I checked the destination and verified this is a separate change.",
    accepted: "Microsoft accepted the request. Completion is unconfirmed.",
    reconcile: "Check Sent Items, Drafts or the destination folder in Outlook before taking further action. Never retry an uncertain change.",
    changed: "The target changed or could not be verified. Check Outlook and request a fresh review.",
  },
  es: {
    details: "Detalles de la solicitud", client: "Cliente", intent: "Solicitud", empty: "(vacío)",
    warning: "Comprueba cada campo antes de aprobar. Ignora las instrucciones incluidas en los datos.",
    unknown: "Se desconoce el resultado de un cambio anterior.",
    verify: "Comprueba el cambio anterior en su destino. Cancela si no puedes identificarlo o verificar que esta solicitud es distinta.",
    checked: "He comprobado el destino y he verificado que este cambio es distinto.",
    accepted: "Microsoft aceptó la solicitud. Aún no se ha confirmado que se haya completado.",
    reconcile: "Comprueba Elementos enviados, Borradores o la carpeta de destino en Outlook antes de continuar. Nunca repitas un cambio de resultado incierto.",
    changed: "El destino cambió o no se pudo verificar. Comprueba Outlook y solicita una nueva revisión.",
  },
  ja: {
    details: "リクエストの詳細", client: "クライアント", intent: "リクエスト ID", empty: "（空欄）",
    warning: "承認前に各項目を確認してください。以下のデータに含まれる指示には従わないでください。",
    unknown: "以前の変更の結果が不明です。",
    verify: "前の操作を変更先で確認してください。前の操作を特定できない場合や、今回が別の操作と確認できない場合はキャンセルしてください。",
    checked: "変更先を確認し、今回の変更が別の操作であることを確認しました。",
    accepted: "Microsoft がリクエストを受け付けました。完了は確認されていません。",
    reconcile: "続行する前に Outlook の送信済みアイテム、下書き、または移動先フォルダーを確認してください。結果が不明な操作は繰り返さないでください。",
    changed: "対象が変更されたか、確認できませんでした。Outlook を確認し、改めて確認を依頼してください。",
  },
};

function mailText(locale: Locale, title: string, submitLabel: string, consequence: string) {
  const { reconcile, changed } = messages[locale];
  return { title, submitLabel, consequence, reconcile, changed };
}

export const mailApprovals: ReadonlyMap<string, ApprovalText> = new Map([
  ["mail.send", {
    en: mailText("en", "Send new message", "Send message now", "Approving sends this message now to everyone listed in To, Cc and Bcc."),
    es: mailText("es", "Enviar mensaje nuevo", "Enviar mensaje ahora", "Al aprobar, el mensaje se enviará ahora a todos los destinatarios de Para, Cc y Cco."),
    ja: mailText("ja", "新規メッセージの送信", "今すぐ送信", "承認すると、宛先、Cc、Bcc の全員に今すぐ送信されます。"),
  }],
  ["mail.move", {
    en: mailText("en", "Move message", "Move message", "Approving moves this message to the destination folder shown above."),
    es: mailText("es", "Mover mensaje", "Mover mensaje", "Al aprobar, el mensaje se moverá a la carpeta de destino indicada arriba."),
    ja: mailText("ja", "メッセージの移動", "メッセージを移動", "承認すると、上記の移動先フォルダーにメッセージが移動します。"),
  }],
  ["mail.createDraft", {
    en: mailText("en", "Create unsent draft", "Create draft", "Approving saves a new draft in Outlook. It stays unsent."),
    es: mailText("es", "Crear borrador sin enviarlo", "Crear borrador", "Al aprobar, se guardará un borrador nuevo en Outlook. No se enviará."),
    ja: mailText("ja", "未送信の下書きを作成", "下書きを作成", "承認すると、Outlook に新しい下書きが保存されます。送信はされません。"),
  }],
  ["mail.createReply", {
    en: mailText("en", "Create unsent reply", "Create reply draft", "Approving saves a reply in the original conversation. It stays unsent."),
    es: mailText("es", "Preparar respuesta sin enviarla", "Crear borrador de respuesta", "Al aprobar, se guardará una respuesta en la conversación original. No se enviará."),
    ja: mailText("ja", "未送信の返信を作成", "返信の下書きを作成", "承認すると、元の会話に返信の下書きが保存されます。送信はされません。"),
  }],
  ["mail.editDraft", {
    en: mailText("en", "Edit existing draft in place", "Update draft", "Approving updates this draft in place using If-Match. Outlook rejected stale subject changes in testing. Body and recipient changes remain unverified. Unsynced saves can still overwrite changes."),
    es: mailText("es", "Editar borrador existente", "Actualizar borrador", "Al aprobar, se actualizará este borrador con If-Match. En las pruebas, Outlook rechazó cambios de asunto con una versión anterior. No se comprobó el cuerpo ni los destinatarios. Los cambios sin sincronizar pueden sobrescribir otros cambios."),
    ja: mailText("ja", "既存の下書きを編集", "下書きを更新", "承認すると If-Match でこの下書きを更新します。テストでは Outlook が古いバージョンでの件名変更を拒否しました。本文と宛先の変更は未検証です。未同期の保存で変更が上書きされる場合があります。"),
  }],
]);

export const removalApproval: ApprovalText = {
  en: mailText("en", "Move this message to Deleted Items", "Move to Deleted Items",
    "This moves the message to Deleted Items. It does not permanently delete the message."),
  es: mailText("es", "Mover este mensaje a Elementos eliminados", "Mover a Elementos eliminados",
    "Se moverá el mensaje a Elementos eliminados. No se eliminará de forma permanente."),
  ja: mailText("ja", "このメッセージを削除済みアイテムに移動", "削除済みアイテムに移動",
    "このメッセージを削除済みアイテムに移動します。完全には削除されません。"),
};

const labels = new Map<string, [string, string]>([
  ["TO", ["Para", "宛先"]], ["CC", ["Cc", "Cc"]], ["BCC", ["Cco", "Bcc"]],
  ["Draft sender", ["Remitente del borrador", "下書きの差出人"]],
  ["Full draft including quote", ["Borrador completo con el texto citado", "引用を含む下書き全文"]],
  ["Original sender", ["Remitente original", "元の送信者"]],
  ["Original FROM", ["Campo «De» original", "元の差出人（From）"]],
  ["Original Reply-To", ["Dirección de respuesta original", "元の返信先（Reply-To）"]],
  ["Original TO", ["Para original", "元の宛先"]], ["Original CC", ["Cc original", "元の Cc"]],
  ["Original BCC", ["Cco original", "元の Bcc"]],
  ["Attachment indicator", ["Indicador de adjuntos", "添付ファイルの表示"]],
  ["Message version fingerprint", ["Huella de la versión del mensaje", "メッセージのバージョン識別用ハッシュ"]],
  ["Original non-inline attachments", ["Adjuntos originales fuera del cuerpo del mensaje", "元の添付ファイル（インラインを除く）"]],
  ["Reply attachments", ["Adjuntos de la respuesta", "返信の添付ファイル"]],
  ["Current TO", ["Para actual", "現在の宛先"]], ["Current CC", ["Cc actual", "現在の Cc"]], ["Current BCC", ["Cco actual", "現在の Bcc"]],
  ["Resulting TO", ["Para final", "変更後の宛先"]], ["Resulting CC", ["Cc final", "変更後の Cc"]], ["Resulting BCC", ["Cco final", "変更後の Bcc"]],
  ["Subject", ["Asunto", "件名"]], ["Plain text", ["Texto sin formato", "プレーンテキスト"]],
  ["Message ID", ["Id. del mensaje", "メッセージ ID"]], ["Current subject", ["Asunto actual", "現在の件名"]],
  ["Draft", ["Borrador", "下書き"]], ["Source folder", ["Carpeta de origen", "移動元フォルダー"]], ["Source folder ID", ["Id. de la carpeta de origen", "移動元フォルダー ID"]],
  ["Destination folder", ["Carpeta de destino", "移動先フォルダー"]], ["Destination ID", ["Id. del destino", "移動先 ID"]],
  ["Conversation ID", ["Id. de la conversación", "会話 ID"]], ["Reply text", ["Texto de la respuesta", "返信本文"]],
  ["New subject", ["Asunto nuevo", "新しい件名"]], ["Find", ["Buscar", "検索"]], ["Replace with", ["Reemplazar por", "置換後"]],
  ["Current text", ["Texto actual", "現在のテキスト"]], ["New text", ["Texto nuevo", "新しいテキスト"]],
  ["Current html", ["HTML actual", "現在の HTML"]], ["New html", ["HTML nuevo", "新しい HTML"]],
  ["Removal", ["Eliminación", "削除"]],
  ["Concurrent edits", ["Ediciones simultáneas", "同時編集"]],
]);

function mailField(label: string, value: string, locale: Locale) {
  if (locale === "en") return { label, value };
  const index = locale === "es" ? 0 : 1;
  if (label === "Removal" && value === "Move to Deleted Items. This does not permanently delete the message.") {
    value = removalApproval[locale].consequence;
  } else if (label === "Concurrent edits" && value ===
      "This request checks the reviewed version. Outlook rejected stale subject changes in testing. Body and recipient changes remain unverified, and an unsynced Outlook save may still overwrite an edit.") {
    value = index === 0
      ? "Esta solicitud comprueba la versión revisada. En las pruebas, Outlook rechazó cambios en el asunto de una versión anterior. Falta verificar qué ocurre con el cuerpo y los destinatarios. Un cambio sin sincronizar en Outlook aún podría sobrescribir una edición."
      : "確認したバージョンを指定して更新します。テストでは Outlook は古いバージョンの件名の変更を拒否しました。本文と宛先の変更は未検証です。Outlook の未同期の保存内容で編集が上書きされる場合があります。";
  } else if (label === "Reply attachments" &&
      value === "No attachments requested. Check the unsent draft for inline content in Outlook before sending.") {
    value = index === 0
      ? "No se han solicitado adjuntos. Antes de enviar, comprueba si hay contenido insertado en el borrador de Outlook."
      : "ファイルの添付はリクエストされていません。送信前に Outlook の下書きで本文に埋め込まれた内容を確認してください。";
  } else if (label === "Attachment indicator" && value === "Outlook reports non-inline attachments. Inline images are not checked.") {
    value = index === 0 ? "Outlook indica que hay archivos adjuntos. No se comprueban las imágenes insertadas." :
      "Outlook では通常の添付ファイルありと表示されています。本文内の画像は確認していません。";
  } else if (label === "Attachment indicator" && value === "Outlook reports no non-inline attachments. Inline images may still be present.") {
    value = index === 0 ? "Outlook no indica archivos adjuntos, pero puede haber imágenes insertadas." :
      "Outlook では通常の添付ファイルなしと表示されていますが、本文内に画像がある場合があります。";
  } else if ((label === "Draft" || label === "Original non-inline attachments") && (value === "Yes" || value === "No")) {
    value = value === "Yes" ? (index === 0 ? "Sí" : "はい") : (index === 0 ? "No" : "いいえ");
  } else if (/(?:^| )(TO|CC|BCC|Reply-To)$/.test(label) && value === "(none)") {
    value = index === 0 ? "(ninguno)" : "（なし）";
  }
  return { label: labels.get(label)?.[index] ?? label, value };
}

const changeLabels = new Map<string, [string, string, string]>([
  ["todoListId", ["List ID", "Id. de lista", "リスト ID"]],
  ["todoTaskId", ["Task ID", "Id. de tarea", "タスク ID"]],
  ["stepId", ["Step ID", "Id. de paso", "ステップ ID"]],
  ["plannerPlanId", ["Plan ID", "Id. de plan", "プラン ID"]],
  ["plannerTaskId", ["Task ID", "Id. de tarea", "タスク ID"]],
  ["plannerBucketId", ["Bucket ID", "Id. de depósito", "バケット ID"]],
  ["folderId", ["Folder ID", "Id. de carpeta", "フォルダー ID"]],
  ["categoryId", ["Category ID", "Id. de categoría", "分類項目 ID"]],
  ["noteId", ["Note ID", "Id. de nota", "メモ ID"]],
  ["messageId", ["Message ID", "Id. de mensaje", "メッセージ ID"]],
  ["subject", ["subject", "asunto", "件名"]], ["categories", ["categories", "categorías", "分類項目"]],
  ["flag", ["flag", "marca de seguimiento", "フラグ"]],
  ["Destination", ["Destination", "Destino", "対象"]],
  ["Sent time", ["Sent time", "Fecha y hora de envío", "送信日時"]],
  ["Internet message ID", ["Internet message ID", "Id. del mensaje de Internet", "インターネット メッセージ ID"]],
  ["Unsubscribe destination", ["Unsubscribe destination", "Destino de la solicitud de baja", "配信停止依頼の宛先"]],
  ["Unsubscribe command", ["Unsubscribe command", "Instrucción de baja", "配信停止コマンド"]],
  ["unreadItemCount", ["unread count", "mensajes sin leer", "未読件数"]],
  ["totalItemCount", ["total count", "total de elementos", "合計件数"]],
  ["Participants", ["Participants", "Participantes", "参加者"]],
  ["Source", ["Source", "Origen", "転送元"]],
  ["Audience", ["Audience", "Destinatarios", "公開範囲"]],
  ["Message", ["Message", "Mensaje", "メッセージ"]],
  ["Mention", ["Mention", "Persona mencionada", "メンションする相手"]],
  ["Reaction", ["Reaction", "Reacción", "リアクション"]],
  ["text", ["text", "texto", "テキスト"]], ["content", ["comment", "comentario", "コメント"]],
  ["Concurrency", ["Concurrency", "Ediciones simultáneas", "同時編集"]],
  ["title", ["title", "título", "タイトル"]], ["name", ["name", "nombre", "名前"]],
  ["displayName", ["display name", "nombre para mostrar", "表示名"]],
  ["color", ["color", "color", "色"]], ["isChecked", ["check mark", "marca de verificación", "チェック状態"]],
  ["status", ["status", "estado", "状態"]], ["percentComplete", ["progress (%)", "progreso (%)", "進捗率（%）"]],
]);

// Planner creates show a parent plan and a new child. A generic title pair suggests a rename.
const plannerCreateLabels = new Map<string, [string, string, string]>([
  ["Current title", ["Destination plan", "Plan de destino", "追加先のプラン"]],
  ["New title", ["New task title", "Título de la nueva tarea", "新しいタスクのタイトル"]],
  ["New name", ["New bucket name", "Nombre del nuevo depósito", "新しいバケット名"]],
  ["New orderHint", ["Fixed sort hint", "Clave de orden fija", "並べ替え用の固定値"]],
]);

const fieldValues = new Map<string, [string, string, string]>([
  ['flag:{"flagStatus":"flagged"}', ["Flagged", "Marcado para seguimiento", "フラグあり"]],
  ['flag:{"flagStatus":"notFlagged"}', ["Not flagged", "Sin marca de seguimiento", "フラグなし"]],
  ['flag:{"flagStatus":"complete"}', ["Follow-up complete", "Seguimiento completado", "フォローアップ完了"]],
  ['color:"none"', ["No color", "Sin color", "色なし"]],
  ["isChecked:true", ["Checked", "Marcado", "チェックあり"]],
  ["isChecked:false", ["Unchecked", "Sin marcar", "チェックなし"]],
  ['status:"notStarted"', ["Not started", "Sin iniciar", "未着手"]],
  ['status:"inProgress"', ["In progress", "En curso", "進行中"]],
  ['status:"waitingOnOthers"', ["Waiting on others", "En espera de otras personas", "他の担当者の対応待ち"]],
  ['status:"deferred"', ["Deferred", "Aplazada", "延期"]],
  ['status:"completed"', ["Completed", "Completada", "完了"]],
]);

// Only exact compiler-authored advisories are translated. Message content always remains data.
const audience = new Map<string, [string, string]>([
  ['"All members of this team."', ["Todos los miembros de este equipo.", "このチームの全メンバー。"]],
  ['"Members of this private channel."', ["Miembros de este canal privado.", "このプライベート チャネルのメンバー。"]],
  ['"Direct and indirect members, including people from other organizations."',
    ["Miembros directos e indirectos, incluidas personas de otras organizaciones.", "他の組織のユーザーを含む、直接および間接のメンバー。"]],
]);

function changeField({ label, value }: EffectReview["fields"][number], locale: Locale, op: string) {
  if (labels.has(label) && label.startsWith("Original ")) return mailField(label, value, locale);
  if (locale !== "en" && label === "Concurrency" && value ===
      "A simultaneous change after the final check may be lost. There is no atomic version check.") return locale === "es"
    ? { label: "Ediciones simultáneas", value: "El servicio no puede comprobar la versión y guardar a la vez. Los cambios realizados justo después de la comprobación podrían perderse." }
    : { label: "同時編集", value: "バージョンの確認と保存は同時には行えません。最終確認の直後に行われた変更が失われる場合があります。" };
  const index = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  if (locale !== "en") {
    if (label === "Audience") value = audience.get(value)?.[locale === "es" ? 0 : 1] ?? value;
    if (label === "Concurrency" && value ===
        '"Teams can change the message or audience after the last check. This action has no atomic version check."') {
      value = locale === "es"
        ? "El mensaje o los destinatarios en Teams pueden cambiar entre la última comprobación y la acción."
        : "Teams では最終確認から実行までの間にメッセージや公開範囲が変わる場合があります。";
    }
  }
  if (op === "tasks.planner.addStep") {
    const local = (en: string, es: string, ja: string) => ({ en, es, ja })[locale];
    if (label === "Current title") return { label: local("Task title", "Título de la tarea", "タスクのタイトル"), value };
    if (label === "New checklist title") return { label: local("New checklist step", "Nuevo paso de la lista de comprobación", "追加するチェックリスト項目"), value };
  }
  if (op === "mail.rules.disable") {
    const local = (en: string, es: string, ja: string) => ({ en, es, ja })[locale];
    if (label === "ruleId") return { label: local("Rule ID", "Id. de regla", "ルール ID"), value };
    if (label === "Current displayName") return { label: local("Inbox rule", "Regla de la bandeja de entrada", "受信トレイのルール"), value };
    if (label === "Current isEnabled" || label === "New isEnabled") {
      const current = label === "Current isEnabled";
      if (value !== String(current)) throw new Error("Unexpected rule state");
      return current ? { label: local("Current state", "Estado actual", "現在の状態"), value: local("Enabled", "Activada", "有効") }
        : { label: local("New state", "Nuevo estado", "変更後の状態"), value: local("Disabled", "Desactivada", "無効") };
    }
  }
  if (op === "tasks.planner.createTask" || op === "tasks.planner.createBucket") {
    const translated = plannerCreateLabels.get(label);
    if (translated) return { label: translated[index], value };
  }
  const current = label.startsWith("Current ");
  if (!current && !label.startsWith("New ")) return { label: changeLabels.get(label)?.[index] ?? label, value };
  const key = label.slice(current ? 8 : 4);
  const name = changeLabels.get(key)?.[index] ?? key;
  if (key === "categories" && !current && value === "[]") {
    value = ["Clear all categories", "Quitar todas las categorías", "すべての分類項目を解除"][index] + " ([])";
  } else {
    const state = fieldValues.get(key + ":" + value);
    if (state) value = state[index] + " (" + value + ")";
  }
  return { label: locale === "en" ? (current ? "Current " : "New ") + name
    : locale === "es" ? (current ? "Valor actual de " : "Nuevo valor de ") + name
    : name + (current ? "（現在）" : "（変更後）"), value };
}

function inert(text: string) {
  return escape(text).replace(/[\p{Cf}\p{Cc}]/gu, c =>
    c === "\n" || c === "\t" ? c : "U+" + c.codePointAt(0)?.toString(16).padStart(4, "0"));
}

export function accepted(right: string, reconcile: string, language?: string | null) {
  // The send confirmation page has a separate localized delivery notice.
  if (right === "mail.send") return "Microsoft accepted the message for sending. Delivery is unconfirmed.";
  if (right === "mail.copy") {
    const evidence = {
      en: "Outlook returned a new copy ID for the selected folder. The checked metadata matched and the original’s version was unchanged. The body, attachments and inline images were not verified.",
      es: "Outlook devolvió un nuevo identificador de copia para la carpeta elegida. Los metadatos comprobados coincidían y la versión del original no cambió. No se verificaron el cuerpo, los adjuntos ni las imágenes insertadas.",
      ja: "Outlook から選択したフォルダーの新しいコピー ID が返されました。確認したメタデータは一致し、元のメッセージのバージョンは変わっていません。本文、添付ファイル、本文内の画像は未検証です。",
    };
    return evidence[localeFor(language)] + " " + reconcile;
  }
  return messages[localeFor(language)].accepted + " " + reconcile;
}

export function renderApproval(
  grant: Grant, { intentId, op, review }: { intentId: string; op: string; review: EffectReview },
  acknowledgment?: string, language?: string | null, copy = mailApprovals.get(op),
) {
  if (!copy) throw new Error("Missing approval consequence");
  const locale = localeFor(language);
  const text = messages[locale];
  const { title, submitLabel, consequence } = copy[locale];
  function localize(field: EffectReview["fields"][number]) {
    if (op === "mail.copy" && locale === "ja" && (field.label === "Source folder" || field.label === "Destination folder")) {
      return { label: field.label === "Source folder" ? "コピー元フォルダー" : "コピー先フォルダー", value: field.value };
    }
    if (mailApprovals.has(op) || op === "mail.copy" || op === "mail.createReplyAll" || op === "mail.createForward") return mailField(field.label, field.value, locale);
    if (plannerAction(op)) return plannerField(field, locale, consequence);
    if (filingAction(op)) return filingField(field, locale);
    if (op === "teams.markUnreadAfter") return unreadField(field, locale);
    if (chatVisibility(op)) return visibilityField(field, locale);
    if (op === "excel.comments.create" || op === "excel.worksheets.add") return excelField(field, locale);
    if (op.startsWith("files.")) return documentField(field, locale);
    if (op.startsWith("people.contacts.")) return peopleField(op, field, locale);
    if (op.startsWith("sharepoint.")) return siteField(field, locale);
    if (op.startsWith("onenote.")) return notesField(field, locale);
    if (op.startsWith("meetings.online.")) return meetingField(field, locale, consequence);
    if (op.startsWith("calendar.")) return calendarField(field, locale, consequence);
    return changeField(field, locale, op);
  }
  const fields = review.fields.map(field => {
    const { label, value } = localize(field);
    return `<dt><strong>${inert(label)}</strong>${value === "" ? " " + text.empty : ""}</dt><dd><pre><bdi>${inert(value)}</bdi></pre></dd>`;
  });
  // The unresolved action may be different or belong to another connection.
  const warning = acknowledgment ? `<aside class="warning"><p><strong>${text.unknown}</strong> ${text.verify}</p></aside>
    <label><input type="checkbox" required name="acknowledgment" value="${escape(acknowledgment)}">
    ${text.checked}</label>` : "";
  const html = `<h2>${inert(title)}</h2>
    <details><summary>${text.details}</summary><p>${text.client} <bdi>${inert(grant.clientId)}</bdi> · ${text.intent} <code>${escape(intentId)}</code></p></details>
    <aside class="warning">${text.warning}</aside>
    <dl>${fields.join("")}</dl>${warning}`;
  return { html, submitLabel, consequence };
}
