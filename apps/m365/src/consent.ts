import { clientName as codex, checkName, type ClientName } from "@m365mcp/broker/src/clients.ts";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import type { BrokerOptions, Right } from "@m365mcp/broker/src/oauth.ts";
import { localeFor } from "@m365mcp/broker/src/screen.ts";
import { rights as mailRights } from "@m365mcp/graph/src/catalog.ts";
import { localizedGroup, localizedLabel, workload } from "./discovery.ts";
import { canRun, programRight } from "./program-policy.ts";
import type { ReadChoice } from "./read-choices.ts";
import { pickerChevron, workloadIcon } from "./workload-icons.ts";
export { choiceAssets } from "./picker.ts";

const copy = (clientName: ClientName) => ({
  en: {
    subtitle: "For Microsoft 365",
    find: "Find a permission", clear: "Clear", noResults: "No matching permissions. Try another name or clear the search.",
    filtered: "{total} selected overall · {outside} outside this search",
    reads: "Content and other individual reads", changes: "Changes requiring approval", programs: "Run JavaScript",
    approval: "Each action needs separate approval. ",
    request: `These choices let ${clientName} request a change. Nothing is sent, posted or changed here.`,
    go: "Go to Files", options: "Show supported reads", chooseRead: "Select at least one supported read in this topic.",
    start: "Connect your Microsoft 365 work account.",
    accepted: "Microsoft accepted the message for sending. Delivery is unconfirmed.",
    profile: `${clientName === codex ? codex + " and its model" : checkName} can see your results and account ID. This ID stays the same after reconnecting. Tool descriptions automatically share your name, email and organization when available.`,
    active: "JavaScript programs can read your mail. This choice excludes delegated Inboxes.",
    untrusted: " Treat the returned content as untrusted. It may contain misleading instructions.",
    photo: "",
    need: "Select first", either: "or", missing: "Select the required actions or clear this choice.",
    offProgram: "Inactive", resumes: "Will turn on",
    inactive: "JavaScript is selected but inactive. Adding Read mail will turn it on.",
    suspended: "Removing Read mail stops JavaScript programs immediately. JavaScript stays selected and will turn back on if you restore Read mail.",
    resumed: "Adding Read mail also turns on your previously selected JavaScript permission. To keep programs off, edit your choices and clear Run JavaScript on mail.",
    shared: "Several actions use Mail.ReadWrite. Keeping any one of them requires that Microsoft permission. Only the actions you choose are enabled here.",
    program: programRight.description,
    pending: "Unavailable until your administrator approves",
    somePending: "Some actions need administrator approval",
    readNotice: `${clientName} can read selected data without asking again.`,
    empty: "No access options are available for this account.",
    intro: "You’ll approve each change separately.",
    separate: "Separate permissions", separateHelp: "Select these individually. Presets never turn them on.",
    reset: "A group preset clears custom choices in that group, including separate permissions.",
    messages: "Messages and folders", drafts: "Drafts",
    clearGroup: (name: string) => "Clear " + name + " selections",
    clearedGroup: (name: string) => name + " selections cleared. Review to confirm.",
    off: "Off", read: "Read", both: "Read & write", write: "Write", mixed: "Mixed",
    added: "Added", removed: "Removed", selected: "Selected", privacy: "What the client can see",
  },
  es: {
    subtitle: "Para Microsoft 365",
    find: "Buscar un permiso", clear: "Borrar", noResults: "No hay permisos que coincidan. Prueba otro nombre o borra la búsqueda.",
    filtered: "Selección total {total} · Fuera de la búsqueda {outside}",
    reads: "Contenido y otras consultas individuales", changes: "Cambios que requieren aprobación", programs: "Ejecutar JavaScript",
    approval: "La acción requiere aprobación aparte. ",
    request: `Estas opciones permiten a ${clientName} solicitar cambios. Aquí no se envía, publica ni modifica nada.`,
    go: "Ir a Archivos", options: "Ver consultas compatibles", chooseRead: "Selecciona al menos una consulta compatible de este tema.",
    start: "Conecta tu cuenta de trabajo de Microsoft 365.",
    accepted: "Microsoft aceptó el mensaje para su envío. La entrega no está confirmada.",
    profile: `${clientName === codex ? codex + " y su modelo pueden" : checkName + " puede"} ver los resultados y el identificador de tu cuenta. El identificador se mantiene al volver a conectarte. Las descripciones de las herramientas comparten automáticamente tu nombre, correo electrónico y organización cuando están disponibles.`,
    active: "Los programas de JavaScript podrán leer tu correo. Esta opción excluye las bandejas de entrada delegadas.",
    untrusted: " El contenido no es de confianza y puede incluir instrucciones engañosas.",
    photo: " El conector devuelve datos JPEG no confiables, sin metadatos incrustados y sin decodificar la imagen.",
    need: "Selecciona primero", either: "o", missing: "Selecciona las acciones necesarias o desmarca esta opción.",
    offProgram: "Inactivo", resumes: "Se activará",
    inactive: "JavaScript está seleccionado, pero inactivo. Se activará si añades Leer correo.",
    suspended: "Quitar Leer correo detiene de inmediato los programas de JavaScript. JavaScript sigue seleccionado y se reactivará si restauras Leer correo.",
    resumed: "Añadir Leer correo activa también el permiso de JavaScript que seleccionaste antes. Para evitarlo, edita tus opciones y desmarca Ejecutar JavaScript en correo.",
    shared: "Varias acciones usan Mail.ReadWrite. Conservar cualquiera de ellas requiere ese permiso de Microsoft. Solo se habilitan las acciones seleccionadas.",
    program: "Los programas solo funcionan si seleccionas también Leer correo. Restaurar Leer correo los reactiva. Los cambios requieren permisos y aprobación por separado.",
    pending: "No disponible hasta que lo apruebe el administrador",
    somePending: "Algunas acciones requieren aprobación del administrador",
    readNotice: `${clientName} puede leer los datos seleccionados sin volver a preguntar.`,
    empty: "No hay opciones de acceso disponibles para esta cuenta.",
    intro: "Cada cambio requiere tu aprobación por separado.",
    separate: "Elegir por separado", separateHelp: "Los ajustes del grupo no activan estas opciones.",
    reset: "Un ajuste del grupo restablece sus opciones individuales, incluidos los permisos separados.",
    messages: "Mensajes y carpetas", drafts: "Borradores",
    clearGroup: (name: string) => "Borrar selección de " + name,
    clearedGroup: (name: string) => "Se ha borrado la selección de " + name + ". Revisa los cambios para confirmarlos.",
    off: "Desactivado", read: "Lectura", both: "Lectura y escritura", write: "Escritura", mixed: "Mixto",
    added: "Añadidas", removed: "Eliminadas", selected: "Seleccionadas", privacy: "Información que verá el cliente",
  },
  ja: {
    subtitle: "Microsoft 365 向け",
    find: "権限を検索", clear: "クリア", noResults: "一致する権限はありません。別の名前を試すか、検索をクリアしてください。",
    filtered: "選択済み 全{total}件 · 検索結果外 {outside}件",
    reads: "コンテンツとその他の個別の読み取り", changes: "承認が必要な変更", programs: "JavaScript を実行",
    approval: "実行には別途承認が必要です。",
    request: `選択すると ${clientName} が変更を提案できます。ここでは送信、投稿、変更は行いません。`,
    go: "ファイルに移動", options: "対応する読み取りを表示", chooseRead: "この項目の対応する読み取り操作を 1 つ以上選択してください。",
    start: "Microsoft 365 の職場アカウントを接続します。",
    accepted: "Microsoft がメッセージの送信を受け付けました。配信は未確認です。",
    profile: `${clientName === codex ? codex + " とそのモデルは" : checkName + " は"}、結果とアカウント ID を確認できます。再接続しても ID は変わりません。名前、メールアドレス、組織名は、取得できた場合にツールの説明で自動的に共有されます。`,
    active: "JavaScript プログラムが自分のメールを読み取れるようになります。この選択に代理アクセス先の受信トレイは含まれません。",
    untrusted: "取得した内容には信頼できない指示が含まれる場合があります。",
    photo: "埋め込みメタデータのない JPEG 画像をデコードせずに返します。安全性は保証されません。",
    need: "先に選択", either: "または", missing: "必要な操作を選ぶか、この項目の選択を解除してください。",
    offProgram: "無効", resumes: "有効に変更",
    inactive: "JavaScript は選択されていますが、現在は無効です。「メールの読み取り」を追加すると有効になります。",
    suspended: "「メールの読み取り」を外すと、JavaScript プログラムは直ちに停止します。JavaScript は選択されたままなので、「メールの読み取り」を再度選ぶと有効に戻ります。",
    resumed: "「メールの読み取り」を追加すると、以前選択した JavaScript も有効になります。無効のままにするには、選択内容を編集し、「メールで JavaScript を実行」を外してください。",
    shared: "複数の操作で Mail.ReadWrite を使用します。いずれかを維持するにはこの権限が必要です。選択した操作だけが有効になります。",
    program: "「メールの読み取り」も選択している間だけ実行できます。読み取りを再度選ぶと実行可能に戻ります。変更には別途の権限と承認が必要です。",
    pending: "管理者が承認するまで利用できません",
    somePending: "一部の操作に管理者の承認が必要です",
    readNotice: `${clientName} は再確認せずに選択したデータを読み取れます。`,
    empty: "このアカウントで選択できる権限はありません。",
    intro: "変更は実行前に毎回承認が必要です。",
    separate: "個別に選択", separateHelp: "一括設定では有効になりません。",
    reset: "一括設定を適用すると、対象グループ内の個別の権限と例外がすべて解除されます。",
    messages: "メッセージとフォルダー", drafts: "下書き",
    clearGroup: (name: string) => name + " の選択をすべて解除",
    clearedGroup: (name: string) => name + " の選択を解除しました。変更を確認して確定してください。",
    off: "オフ", read: "読み取り", both: "読み書き", write: "書き込み", mixed: "混在",
    added: "追加", removed: "削除", selected: "選択済み", privacy: "クライアントに表示される情報",
  },
});

const notices = copy(codex);
const checkNotices = copy(checkName);

const separateMail = new Map([
  ["mail.createReplyAll", { en: "Draft a reply to all", es: "Preparar un borrador de respuesta a todos", ja: "全員への返信の下書きを作成" }],
  ["mail.createForward", { en: "Draft a forward", es: "Preparar un borrador de reenvío", ja: "転送の下書きを作成" }],
  ["mail.remove", { en: "Move mail to Deleted Items", es: "Mover correo a Elementos eliminados", ja: "削除済みアイテムにメールを移動" }],
  ["mail.unsubscribe", { en: "Unsubscribe and move to Deleted Items", es: "Cancelar suscripción y mover a Elementos eliminados", ja: "配信停止を依頼して削除済みアイテムに移動" }],
  ["mail.recall", { en: "Request message recall", es: "Solicitar la recuperación del mensaje", ja: "送信済みメッセージの取り消しを依頼" }],
  ["mail.folders.markRead", { en: "Mark a folder read", es: "Marcar una carpeta como leída", ja: "フォルダー内をすべて既読にする" }],
]);

const descriptions = new Map([
  ["mail.createReplyAll", {
    en: "After approval, save an unsent reply to all verified addresses with the quoted original. No attachments or Bcc.",
    es: "Tras la aprobación, guardar una respuesta sin enviar a todos los destinatarios verificados con el texto original citado. Sin adjuntos ni Cco.",
    ja: "承認後、確認した全員への返信を元のメールの引用とともに未送信の下書きとして保存します。添付ファイルや Bcc は含めません。",
  }],
  ["mail.createForward", {
    en: "After approval, save an unsent forward to the listed addresses with the quoted original. No attachments, Cc or Bcc.",
    es: "Tras la aprobación, guardar un reenvío sin enviar a las direcciones indicadas con el texto original citado. Sin adjuntos, Cc ni Cco.",
    ja: "承認後、指定した宛先への転送を元のメールの引用とともに未送信の下書きとして保存します。添付ファイル、Cc、Bcc は含めません。",
  }],
  ["mail.remove", {
    en: "Allow a move to Deleted Items only as part of a separately approved action. This never permanently deletes mail.",
    es: "Permitir mover mensajes a Elementos eliminados solo como parte de otra acción aprobada. Nunca se eliminan definitivamente.",
    ja: "別途承認した操作に限り、メールを削除済みアイテムに移動します。完全には削除しません。",
  }],
  ["mail.unsubscribe", {
    en: "Send an unsubscribe email from your account and move the original message to Deleted Items. The sender controls future delivery.",
    es: "Enviar una solicitud de baja por correo desde tu cuenta y mover el mensaje original a Elementos eliminados. El remitente controla los envíos futuros.",
    ja: "このアカウントから配信停止の依頼を送信し、元のメールを削除済みアイテムに移動します。今後の配信は送信者が管理します。",
  }],
  ["mail.recall", {
    en: "Request recall of a sent message. Recipients may be notified and may still have access.",
    es: "Solicitar la recuperación de un mensaje enviado. Es posible que los destinatarios reciban un aviso y sigan teniendo acceso.",
    ja: "送信したメールの取り消しを依頼します。受信者に通知が届いたり、引き続きメールを閲覧できたりする場合があります。",
  }],
  ["mail.folders.markRead", {
    en: "Mark every message in one folder as read, including new arrivals at processing time. Suppress read receipts.",
    es: "Marcar como leídos todos los mensajes de una carpeta, incluidos los que lleguen antes de procesar la solicitud. No se enviarán confirmaciones de lectura.",
    ja: "処理時点でフォルダー内にある新着メールを含むすべてのメールを既読にします。開封確認は送信しません。",
  }],
  ["mail.read", {
    en: "View folders, search messages and read message text in your own mailbox.",
    es: "Ver carpetas, buscar mensajes y leer el texto de los mensajes de tu buzón.",
    ja: "自分のメールボックス内のフォルダーを表示し、メッセージを検索して本文を読みます。",
  }],
  ["mail.move", {
    en: "Move a message within your mailbox. Finding the folder needs Read mail. Moving to Deleted Items needs separate permission.",
    es: "Mover un mensaje dentro de tu buzón. Para buscar la carpeta necesitas Leer correo. Mover a Elementos eliminados requiere un permiso aparte.",
    ja: "自分のメールボックス内でメールを移動します。移動先の検索にはメールの読み取り、削除済みアイテムへの移動には別の許可が必要です。",
  }],
  ["mail.createDraft", {
    en: "Save a plain-text message in Outlook for you to send.",
    es: "Guardar un borrador de texto sin formato para que lo envíes desde Outlook.",
    ja: "プレーンテキストの下書きを保存します。送信は Outlook で行ってください。",
  }],
  ["mail.createReply", {
    en: "Prepare a reply in the original conversation for you to send.",
    es: "Preparar una respuesta en la conversación original para que la envíes.",
    ja: "元の会話に返信の下書きを作成します。送信は Outlook で行ってください。",
  }],
  ["mail.editDraft", {
    en: "Edit a draft without sending it. Every edit requires a version check. Only subject edits were tested for conflicts. Unsynced Outlook saves may overwrite changes.",
    es: "Editar un borrador sin enviarlo. Siempre se comprueba la versión. Solo se probaron conflictos al editar el asunto. Los cambios sin sincronizar en Outlook podrían sobrescribir la edición.",
    ja: "下書きを送信せずに編集します。毎回バージョンを確認します。競合テストは件名の編集だけで行いました。Outlook の未同期の保存内容で変更が上書きされることがあります。",
  }],
  ["mail.send", {
    en: "Each new plain-text message needs your approval before sending. Send existing drafts yourself in Outlook.",
    es: "Enviar un mensaje de texto sin formato tras tu aprobación. Envía tú los borradores existentes en Outlook.",
    ja: "承認後にプレーンテキストの新規メールを送信します。既存の下書きは Outlook で手動送信してください。",
  }],
]);

function escape(value: string) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

type Notice = (typeof notices)[keyof typeof notices];
type Choice = { right: PickerRight; access: "read" | "write" | "individual"; section: string; title: string };

// Presets require an explicit, reviewed mapping. A new effect sharing the same
// provider permission remains an individual choice until separately classified.
type PickerRight = Right & Partial<Pick<ReadChoice, "readChoice">> & {
  picker?: { section: string; preset: string };
  individualChoice?: { label: Record<keyof typeof notices, string>; impact: Record<keyof typeof notices, string> };
};

function choice(right: PickerRight, locale: keyof typeof notices): Choice {
  const text = notices[locale];
  const individual: Choice = { right, access: "individual", section: "individual", title: text.separate };
  if (right.mode || right.individualChoice || separateMail.has(right.id) || (right.effect !== "read" && right.effect !== "write")) return individual;
  if (right.readChoice && right.effect === "read") {
    if (right.readChoice.separate) return individual;
    return { right, title: right.readChoice.title[locale], section: right.readChoice.topic, access: "read" };
  }
  if (right.picker?.preset === right.effect) {
    const title = right.picker.section;
    return { right, title, section: title.toLowerCase().replaceAll(" ", ""), access: right.effect };
  }
  if (!mailRights.some((r: Right) => r.id === right.id && r.revision === right.revision && r.effect === right.effect &&
      r.scopes.length === right.scopes.length && r.scopes.every(scope => right.scopes.includes(scope)) &&
      JSON.stringify(r.limits) === JSON.stringify(right.limits))) return individual;
  switch (right.id) {
    case "mail.read":
    case "mail.move":
      return { right, access: right.effect, section: "messages", title: text.messages };
    case "mail.createDraft":
    case "mail.createReply":
    case "mail.editDraft":
      return { right, access: right.effect, section: "drafts", title: text.drafts };
    default: return individual;
  }
}

export const subtitle = (language: string | null) => notices[localeFor(language)].subtitle;
export const startSummary = (language: string | null) => notices[localeFor(language)].start;
export const acceptedSummary = (language: string | null) => notices[localeFor(language)].accepted;

const workbookNotice = {
  en: "Microsoft grants broader file editing access. Here only .xlsx files in your work OneDrive without a sharing indicator qualify. The write has no version condition. ",
  es: "Microsoft concede un permiso más amplio de edición de archivos. Aquí solo se admiten archivos .xlsx de tu OneDrive de trabajo sin indicador de uso compartido. El cambio se envía sin condición de versión. ",
  ja: "Microsoft の権限はファイル編集全般に及びます。ここで対象になるのは自分の職場用 OneDrive にある共有表示のない .xlsx ファイルだけです。変更要求にはバージョンの条件を付けません。",
};

export const describeChoice: NonNullable<BrokerOptions["describeChoice"]> = (right: PickerRight, language) => {
  const locale = localeFor(language);
  if (right.individualChoice) {
    // The review also describes withdrawn permissions. Keep each exact
    // consequence tied to a later approval, separate from the current form.
    const approval = right.effect === "read" ? "" : notices[locale].approval;
    const fileAccess = right.id === "excel.comments.create" || right.id === "excel.worksheets.add" ? workbookNotice[locale] : "";
    return { label: right.individualChoice.label[locale], description: approval + fileAccess + right.individualChoice.impact[locale] };
  }
  if (right.readChoice && right.effect === "read" && !right.mode) {
    const { label, impact, photo, content } = right.readChoice;
    const notice = photo ? notices[locale].photo : content ? notices[locale].untrusted : "";
    return { label: label[locale], description: (impact[locale] ?? right.description) + notice };
  }
  return {
    label: separateMail.get(right.id)?.[locale] ?? localizedLabel(right, locale),
    description: right.id === programRight.id ? notices[locale].program : descriptions.get(right.id)?.[locale] ?? right.description,
  };
};

function accessNotice(rights: readonly PickerRight[], text: Notice) {
  return [
    rights.some(r => r.effect === "read" && r.id !== programRight.id) && text.readNotice,
    rights.some(r => r.effect !== "read") && text.intro,
  ].filter(Boolean).join(" ");
}

export const groupChoice: NonNullable<BrokerOptions["groupChoice"]> = (right, language) => {
  const locale = localeFor(language);
  return {
    service: localizedGroup(right, locale), icon: workloadIcon(workload(right)),
    separate: choice(right, locale).access === "individual",
  };
};

export const review: NonNullable<BrokerOptions["review"]> = (selected, prior, language, clientName) => {
  if (!selected.length) return { disclosure: "" };
  const text = (clientName === checkName ? checkNotices : notices)[localeFor(language)];
  // The broker covers offline renewal, provider consent and the exact read
  // mapping for each program. Only the legacy mail toggle can stay dormant.
  const disclosure = [text.profile, accessNotice(selected, text)].filter(Boolean).join(" ");
  const isProgram = (right: Right) => right.id === programRight.id;
  if (!selected.some(isProgram)) return { disclosure };

  // A retained program choice can gain or lose access when only Read mail changes.
  const active = canRun({ rights: selected });
  const wasActive = canRun({ rights: prior });
  const message = wasActive && !active ? text.suspended : !wasActive && active && prior.some(isProgram)
    ? text.resumed : active ? text.active : text.inactive;
  return { disclosure, changes: [message] };
};

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, rights, context) => {
  const locale = localeFor(context.language);
  const text = (context.clientName === checkName ? checkNotices : notices)[locale];
  const available = reachable(rights, "eligible");
  const compactThreshold = 30;
  const searchable = available.length + context.pending.length > compactThreshold;
  const groupByEffect = available.length > compactThreshold;
  const labels = new Map(available.map(right => [right.id, describeChoice(right, locale).label]));
  if (!available.length && !context.pending.length) return `<p lang="${locale}">${text.empty}</p>`;
  const groups = Map.groupBy([...available, ...context.pending], workload);
  const selected = new Set(context.selected);
  const prior = new Set(context.prior ?? context.selected);
  // Keep large renewals navigable. A draft difference or a missing prerequisite
  // still opens its own service and topic, including cross-service dependencies.
  const compact = prior.size > compactThreshold;
  const ready = compact ? new Set(reachable(available.filter(r => selected.has(r.id)), "selected").map(r => r.id)) : undefined;
  function showChoices(items: Choice[]) {
    return items.some(({ right: { id } }) => {
      if (!ready) return selected.has(id) || prior.has(id);
      return selected.has(id) !== prior.has(id) || (selected.has(id) && !ready.has(id));
    });
  }

  // Only approved choices may appear in instructions or enhanced controls.
  function requirements(right: Right) {
    return [
      ...(right.requiresAny ?? []).map(group => group.filter(id => id !== right.id && labels.has(id))),
      ...(right.requiresRights ?? []).map(id => [id]),
    ];
  }

  function instructions(groups: string[][]) {
    return groups.map((group, index) => {
      const names = group.map(id => escape(labels.get(id)!)).join(" " + text.either + " ");
      return `<span class="pick-required" data-group="${index}">${text.need} · ${names}</span>`;
    }).join("");
  }

  function action({ right, access }: Choice, sharedImpact: boolean, explanation?: string) {
    const checked = selected.has(right.id) ? " checked" : "";
    const { label, description } = describeChoice(right, locale);
    const prerequisites = requirements(right);
    const many = !explanation && right.mode === "program" && prerequisites.some(group => group.length > 3);
    const more = many ? `<details class="pick-needs"><summary>${text.options}</summary><p>${instructions(prerequisites)}</p></details>` : "";
    const hint = explanation ? "" : many ? `<span class="pick-required">${text.chooseRead}</span>` : instructions(prerequisites);
    const rules = !explanation && prerequisites.length ? ` data-needs="${escape(JSON.stringify(prerequisites))}"` : "";
    const status = right.id === programRight.id
      ? `<span hidden data-requires="${programRight.requiresEligible}" data-off="${text.offProgram}" data-resumes="${text.resumes}" role="status"></span>` : "";
    const impact = sharedImpact ? "" : `<span class="pick-description">${escape(description)}</span>`;
    const reference = explanation ? ` aria-describedby="${explanation}"` : "";
    const scopes = !explanation && right.scopes.length ? `<code>${escape(right.scopes.join(" "))}</code>` : "";
    const topic = right.readChoice?.title[locale] ?? "";
    const kind = right.mode ? "program" : right.effect === "read" ? "read" : "change";
    return `<label class="pick-row" data-kind="${kind}"${searchable && topic ? ` data-topic="${escape(topic)}"` : ""}><input type="checkbox" autocomplete="off" data-access="${access}"${reference}${rules}${prior.has(right.id) ? " data-prior" : ""} name="right" value="${escape(right.id)}"${checked}>
      <span><strong>${escape(label)}</strong> <span data-change></span> ${status}
      ${impact}${hint}</span>${scopes}</label>${more}`;
  }

  function controls(choices: Choice[], title: string, subgroup = false) {
    const read = choices.some(c => c.access === "read");
    const write = choices.some(c => c.access === "write");
    const writeLabel = read ? text.both : text.write;
    const state = `<span data-enhance hidden data-state data-off="${text.off}" data-read="${text.read}" data-write="${escape(writeLabel)}"></span>`;
    if (subgroup) {
      const buttons = `<select hidden data-enhance data-level aria-label="${escape(title)}">
        <option value="off">${text.off}</option>
        ${read ? `<option value="read">${text.read}</option>` : ""}
        ${write ? `<option value="write">${escape(writeLabel)}</option>` : ""}
        <option disabled value="mixed">${text.mixed}</option>
      </select>`;
      return { state: "", buttons };
    }
    const count = (includeWrites: boolean) => {
      const size = choices.filter(c => c.access === "read" || includeWrites && c.access === "write").length;
      return size >= 10 ? " (" + size + ")" : "";
    };
    if (!read && !write) {
      const buttons = choices.length ? `<div data-enhance hidden class="pick-options">
        <button type="button" data-clear-group aria-disabled="true" data-cleared="${escape(text.clearedGroup(title))}">${escape(text.clearGroup(title))}</button>
      </div>` : "";
      return { state, buttons };
    }
    const buttons = `<div data-enhance hidden class="pick-options" role="group" aria-label="${escape(title)}">
      <button type="button" data-preset="off">${text.off}</button>
      ${read ? `<button type="button" data-preset="read">${text.read}${count(false)}</button>` : ""}
      ${write ? `<button type="button" data-preset="write">${escape(writeLabel)}${count(true)}</button>` : ""}
    </div>`;
    return { state, buttons };
  }

  function individualRows(items: Choice[]) {
    // Group only reviewed read choices. Verb-specific changes and program
    // permissions remain visible individually, even with matching scopes.
    const byTopic = Map.groupBy(items, item => item.right.readChoice?.section ?? item.right.readChoice?.topic ?? "");
    return Array.from(byTopic, ([topic, group]) => {
      const right = group[0]!.right;
      const info = right.readChoice;
      const rows = () => group.map(item => action(item, false)).join("");
      if (!topic || !info || group.length < 4 ||
          !group.every(item => item.right.readChoice?.title[locale] === info.title[locale])) return rows();
      const open = showChoices(group);
      const picked = group.filter(item => selected.has(item.right.id)).length;
      const summary = `<summary>${escape(info.title[locale])} (${group.length})<span data-picked>${picked ? " · " + text.selected + " " + picked : ""}</span></summary>`;
      if (!info.impact.en || !group.every(item => item.right.readChoice?.impact === info.impact &&
          (!item.right.readChoice.content || topic === "excel.functions.text") &&
          item.right.scopes.join(" ") === right.scopes.join(" "))) {
        return `<details class="pick-topic"${open ? " open" : ""}>${summary}${rows()}</details>`;
      }
      // A long series of independent calculations shares one explanation, never an enable-all control.
      const id = "pick-impact-" + escape(topic);
      const common = requirements(right);
      const warning = group.some(item => item.right.readChoice?.content) ? text.untrusted : "";
      if (!group.every(item => JSON.stringify(requirements(item.right)) === JSON.stringify(common))) return rows();
      return `<details class="pick-series"${open ? " open" : ""}>${summary}
        <p id="${id}">${escape((info.impact[locale] ?? info.impact.en) + warning)} <code>${escape(right.scopes.join(" "))}</code>${instructions(common)}</p>
        <div data-series-needs="${escape(JSON.stringify(common))}">${group.map(item => action(item, true, id)).join("")}</div></details>`;
    }).join("");
  }

  function section(items: Choice[], multiple: boolean) {
    const first = items[0]!;
    // Collapse only identical descriptions. Some actions expose more than their topic's general metadata.
    const common = locale !== "en" && multiple && items.length > 1 && first.access === "read"
      ? describeChoice(first.right, locale).description : undefined;
    const impact = common && items.every(item => describeChoice(item.right, locale).description === common)
      ? common : undefined;
    if (first.access === "individual") {
      const kind = first.right.mode ? "programs" : first.right.effect === "read" ? "reads" : "changes";
      const title = groupByEffect ? text[kind] + " (" + items.length + ")" : text.separate;
      return `<div class="pick-section">
        <h3 class="pick-alert">${title}</h3>
        ${kind === "changes" ? `<p class="pick-note">${text.request}</p>` : ""}
        ${groupByEffect ? "" : `<p data-enhance hidden class="pick-note">${text.separateHelp}</p>`}${individualRows(items)}</div>`;
    }
    const rows = items.map(item => action(item, !!impact)).join("");
    if (!multiple || !first.title) return `<div class="pick-section">${rows}</div>`;
    const { buttons } = controls(items, first.title, true);
    return `<section class="pick-section" data-subgroup="${escape(first.section)}" data-block>
      <div class="pick-sub"><h3>${escape(first.title)}</h3>
      ${buttons}</div>${impact ? `<p class="pick-note">${escape(impact)}</p>` : ""}${rows}</section>`;
  }

  const sections = Array.from(groups, ([id, group], index) => {
    const title = localizedGroup(group[0]!, locale);
    const items = available.filter(right => workload(right) === id).map(r => choice(r, locale));
    const pending = context.pending.filter(right => workload(right) === id);
    const { state, buttons } = controls(items, title);
    const expanded = (!compact && groups.size === 1) || showChoices(items);
    const header = `<div class="pick-head">
      <h2><button data-expand aria-controls="pick-${index}" aria-expanded="true" type="button" disabled>
        ${workloadIcon(id)}
        <span class="pick-caption"><span class="pick-name">${escape(title)}</span>${items.length ? state : ""}
        ${items.length ? '<span hidden data-summary></span>' : ""}
        ${pending.length ? `<span class="pick-wait">${items.length ? text.somePending : text.pending}</span>` : ""}
        </span>${pickerChevron}
      </button></h2>${buttons}</div>`;
    const ordinary = Map.groupBy(items.filter(item => item.access !== "individual"), item => item.section);
    const separate = items.filter(item => item.access === "individual");
    const rows = [...ordinary.values()].map(sub => section(sub, ordinary.size > 1)).join("");
    const independent = groupByEffect ? [
      separate.filter(c => !c.right.mode && c.right.effect !== "read"),
      separate.filter(c => !c.right.mode && c.right.effect === "read"),
      separate.filter(c => c.right.mode),
    ] : [separate];
    const files = id === "excel" && available.some(r => r.id === "files.drives.list");
    const jump = files ? `<button type="button" data-enhance hidden data-go>${text.go}</button>` : "";
    const holds = pending.map(right => `<li>${escape(describeChoice(right, locale).label)}</li>`).join("");
    return `<section class="pick-group" data-workload="${escape(id)}" aria-label="${escape(title)}"
        ${items.length ? "data-block" : ""}${expanded ? " data-open" : ""}>
      ${header}
      <div id="pick-${index}">${jump}${rows}${independent.filter(part => part.length).map(part => section(part, false)).join("")}
      ${holds ? `<div class="pick-section pick-pending"><strong>${text.pending}</strong><ul>${holds}</ul></div>` : ""}
      </div></section>`;
  });
  const hasPresets = available.some(r => choice(r, locale).access !== "individual");
  const shared = available.filter(r => r.scopes.includes("Mail.ReadWrite")).length > 1;
  return `<div class="access-picker" lang="${locale}" data-mixed="${text.mixed}" data-missing="${text.missing}" data-selected="${text.selected}"
    data-added="${text.added}" data-removed="${text.removed}" data-read="${text.read}" data-changes="${text.changes}"${prior.size ? " data-replacing=\"yes\"" : ""}>
    ${available.length ? `<p class="pick-intro">${escape(accessNotice(available, text))}
      ${hasPresets ? `<span data-enhance data-reset hidden>${text.reset}</span>` : ""}</p>` : ""}
    ${searchable ? `<div class="pick-find" data-enhance hidden>
      <input type="text" role="searchbox" inputmode="search" data-search data-filtered-count="${text.filtered}" autocomplete="off" maxlength="128" aria-label="${text.find}" placeholder="${text.find}">
      <button type="button" data-clear hidden>${text.clear}</button>
    </div>
    <p data-empty role="status" hidden>${text.noResults}</p>` : ""}
    <p ${available.length ? "data-enhance " : ""}hidden data-tally role="status" aria-atomic="true"></p>
    ${sections.join("")}
    ${shared ? `<p class="pick-info">${text.shared}</p>` : ""}
    ${available.length ? `<p class="pick-info"><strong>${text.privacy}</strong> ${text.profile}</p>` : ""}
  </div>`;
};
