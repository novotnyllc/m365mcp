import { clientName } from "@m365mcp/broker/src/clients.ts";
import type { BrokerOptions, Right } from "@m365mcp/broker/src/oauth.ts";
import { rights as mailRights } from "@m365mcp/graph/src/catalog.ts";
import { language, localizedGroup, localizedLabel } from "./discovery.ts";
import { programRight } from "./program-policy.ts";
export { choiceAssets } from "./picker.ts";

const notices = {
  en: {
    profile: "The client and its model can see your account ID, name, email, organization and requested results when available. Your ID stays the same after reconnecting.",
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
    off: "Off", read: "Read", both: "Read & write", write: "Write", mixed: "Mixed",
    added: "Added", removed: "Removed", selected: "Selected", privacy: "What the client can see",
  },
  es: {
    profile: "El cliente y su modelo pueden ver el identificador de tu cuenta, tu nombre, correo electrónico, organización y resultados solicitados si están disponibles. El identificador se mantiene al volver a conectarte.",
    shared: "Varias acciones usan Mail.ReadWrite. Conservar cualquiera de ellas requiere ese permiso de Microsoft. Solo se habilitan las acciones seleccionadas.",
    program: "Selecciona también Leer correo. Esta opción por sí sola no da acceso al correo. Los cambios requieren permisos y aprobación por separado.",
    pending: "No disponible hasta que lo apruebe el administrador",
    somePending: "Algunas acciones requieren aprobación del administrador",
    readNotice: `${clientName} puede leer los datos seleccionados sin volver a preguntar.`,
    empty: "No hay opciones de acceso disponibles para esta cuenta.",
    intro: "Revisarás cada cambio antes de aplicarlo.",
    separate: "Elegir por separado", separateHelp: "Los ajustes del grupo no activan estas opciones.",
    reset: "Un ajuste del grupo restablece sus opciones individuales, incluidos los permisos separados.",
    messages: "Mensajes y carpetas", drafts: "Borradores",
    off: "Desactivado", read: "Lectura", both: "Lectura y escritura", write: "Escritura", mixed: "Mixto",
    added: "Añadidas", removed: "Eliminadas", selected: "Seleccionadas", privacy: "Información que verá el cliente",
  },
  ja: {
    profile: "クライアントとそのモデルには、アカウント識別子、利用可能な名前、メールアドレス、組織名、要求された結果が表示されます。再接続しても識別子は変わりません。",
    shared: "複数の操作で Mail.ReadWrite を使用します。いずれかを維持するにはこの権限が必要です。選択した操作だけが有効になります。",
    program: "「メールの読み取り」も選択してください。この項目だけではメールにアクセスできません。変更には別途の権限と承認が必要です。",
    pending: "管理者が承認するまで利用できません",
    somePending: "一部の操作に管理者の承認が必要です",
    readNotice: `${clientName} は再確認せずに選択したデータを読み取れます。`,
    empty: "このアカウントで選択できる権限はありません。",
    intro: "変更は実行前に毎回確認できます。",
    separate: "個別に選択", separateHelp: "一括設定では有効になりません。",
    reset: "一括設定を適用すると、対象グループ内の個別の権限と例外がすべて解除されます。",
    messages: "メッセージとフォルダー", drafts: "下書き",
    off: "オフ", read: "読み取り", both: "読み書き", write: "書き込み", mixed: "混在",
    added: "追加", removed: "削除", selected: "選択済み", privacy: "クライアントに表示される情報",
  },
};

const descriptions = new Map([
  ["mail.read", {
    en: "View folders, search messages and read mail in your mailbox.",
    es: "Ver carpetas, buscar mensajes y leer correos de tu buzón.",
    ja: "自分のメールボックス内のフォルダーを表示し、メッセージを検索して本文を読みます。",
  }],
  ["mail.move", {
    en: "Move one message to another folder in your mailbox.",
    es: "Mover un mensaje a otra carpeta de tu buzón.",
    ja: "メッセージを自分のメールボックス内の別のフォルダーに移動します。",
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
    en: "Edit a draft without sending it. You could lose changes saved in Outlook at the same time.",
    es: "Editar un borrador sin enviarlo. Los cambios que guardes a la vez en Outlook podrían perderse.",
    ja: "下書きを送信せずに編集します。同時に Outlook で保存した変更が失われる場合があります。",
  }],
  ["mail.send", {
    en: "Each new plain-text message needs your approval before sending. Send existing drafts yourself in Outlook.",
    es: "Enviar un mensaje de texto sin formato tras tu aprobación. Envía tú los borradores existentes en Outlook.",
    ja: "承認後にプレーンテキストの新規メールを送信します。既存の下書きは Outlook で手動送信してください。",
  }],
]);

const icons = new Map([
  ["mail", "M3 5h18v14H3z M3 6l9 7 9-7"],
  ["calendar", "M3 5h18v16H3z M7 3v4m10-4v4M3 10h18M7 14h2m3 0h2m-7 3h2"],
  ["people", "M16 20v-1a6 6 0 0 0-12 0v1M14 7a4 4 0 1 1-8 0 4 4 0 1 1 8 0M18 5a3 3 0 0 1 0 6m0 3q4 1 4 6"],
  ["tasks", "M3 6l2 2 4-5m3 3h9M3 13l2 2 4-5m3 3h9M3 20h6m3 0h9"],
  ["teams", "M3 4h18v13h-9l-6 4v-4H3zM7 9h10M7 12h6"],
  ["meetings", "M3 6h12v12H3z M15 10l6-3v10l-6-3"],
  ["files", "M3 5h7l2 3h9v12H3zM3 11h18"],
  ["excel", "M3 4h18v16H3zM3 9h18M3 14h18M9 9v11M15 9v11"],
  ["sharepoint", "M8 3h8v6H8zM3 15h7v6H3zM14 15h7v6h-7zM12 9v3m-6 3v-3h12v3"],
  ["onenote", "M5 3h15v18H5zM3 7h4m-4 5h4m-4 5h4M10 8h6m-6 4h6"],
]);
function icon(path: string, arrow = false) {
  const size = arrow ? 18 : 23;
  return `<svg aria-hidden="true" class="${arrow ? "pick-arrow" : "pick-icon"}" width="${size}" height="${size}"
    viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linejoin="round" stroke-linecap="round"><path d="${path}"/></svg>`;
}

function escape(value: string) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

type Notice = (typeof notices)[keyof typeof notices];
type Choice = { right: Right; access: "read" | "write" | "individual"; section: string; title: string };

// Presets require an explicit, reviewed mapping. A new effect sharing the same
// provider permission remains an individual choice until separately classified.
function choice(right: Right & { picker?: { section: string; preset: string } }, text: Notice): Choice {
  const individual: Choice = { right, access: "individual", section: "individual", title: text.separate };
  if (right.mode || (right.effect !== "read" && right.effect !== "write")) return individual;
  if (right.picker?.preset === right.effect) {
    const title = right.picker.section;
    return { right, title, section: title.toLowerCase().replaceAll(" ", ""), access: right.effect };
  }
  if (!mailRights.some(r => r.id === right.id && r.revision === right.revision && r.effect === right.effect)) return individual;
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

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, rights, context) => {
  const locale = language(context.language?.split(/[,;]/)[0]?.trim());
  const text = notices[locale];
  const available = rights.filter(right => right.id !== programRight.id || rights.some(r => r.id === "mail.read"));
  if (!available.length && !context.pending.length) return `<p lang="${locale}">${text.empty}</p>`;
  const workload = (right: Right) => right.id.split(".", 1)[0] ?? "";
  const groups = Map.groupBy([...available, ...context.pending], workload);
  const selected = new Set(context.selected);
  const prior = new Set(context.prior ?? context.selected);

  function action({ right, access }: Choice) {
    const checked = selected.has(right.id) ? " checked" : "";
    const description = right.id === programRight.id ? text.program : descriptions.get(right.id)?.[locale] ?? right.description;
    const scopes = right.scopes.length ? `<code>${escape(right.scopes.join(" "))}</code>` : "";
    return `<label class="pick-row"><input type="checkbox" autocomplete="off" data-access="${access}"${prior.has(right.id) ? " data-prior" : ""} name="right" value="${escape(right.id)}"${checked}>
      <span><strong>${escape(localizedLabel(right, locale))}</strong> <span data-change></span>
      <span class="pick-description">${escape(description)}</span></span>${scopes}</label>`;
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
    const buttons = !read && !write ? "" : `<div data-enhance hidden class="pick-options" role="group" aria-label="${escape(title)}">
      <button type="button" data-preset="off">${text.off}</button>
      ${read ? `<button type="button" data-preset="read">${text.read}</button>` : ""}
      ${write ? `<button type="button" data-preset="write">${escape(writeLabel)}</button>` : ""}
    </div>`;
    return { state, buttons };
  }

  function section(items: Choice[], multiple: boolean) {
    const first = items[0]!;
    const rows = items.map(action).join("");
    if (first.access === "individual") return `<div class="pick-section">
      <h3 class="pick-alert">${text.separate}</h3>
      <p data-enhance hidden class="pick-note">${text.separateHelp}</p>${rows}</div>`;
    if (!multiple || !first.title) return `<div class="pick-section">${rows}</div>`;
    const { buttons } = controls(items, first.title, true);
    return `<section class="pick-section" data-subgroup="${escape(first.section)}" data-block>
      <div class="pick-sub"><h3>${escape(first.title)}</h3>
      ${buttons}</div>${rows}</section>`;
  }

  const sections = Array.from(groups, ([id, group], index) => {
    const title = localizedGroup(group[0]!, locale);
    const items = available.filter(right => workload(right) === id).map(r => choice(r, text));
    const pending = context.pending.filter(right => workload(right) === id);
    const { state, buttons } = controls(items, title);
    const expanded = groups.size === 1 || items.some(c => selected.has(c.right.id) || prior.has(c.right.id));
    const header = `<div class="pick-head">
      <h2><button data-expand aria-controls="pick-${index}" aria-expanded="true" type="button" disabled>
        ${icon(icons.get(id) ?? "M3 3h18v18H3z")}
        <span class="pick-name">${escape(title)}</span>${items.length ? state : ""}
        ${pending.length ? `<span class="pick-wait">${items.length ? text.somePending : text.pending}</span>` : ""}
        ${icon("M9 6l6 6-6 6", true)}
      </button></h2>${buttons}</div>`;
    const ordinary = Map.groupBy(items.filter(item => item.access !== "individual"), item => item.section);
    const separate = items.filter(item => item.access === "individual");
    const rows = [...ordinary.values()].map(sub => section(sub, ordinary.size > 1)).join("");
    const holds = pending.map(right => `<li>${escape(localizedLabel(right, locale))}</li>`).join("");
    return `<section class="pick-group" data-workload="${escape(id)}" aria-label="${escape(title)}"
        ${items.length ? "data-block" : ""}${expanded ? " data-open" : ""}>
      ${header}
      ${separate.length ? '<p hidden data-separate class="pick-alert"></p>' : ""}
      <div id="pick-${index}">${rows}${separate.length ? section(separate, false) : ""}
      ${holds ? `<div class="pick-section pick-pending"><strong>${text.pending}</strong><ul>${holds}</ul></div>` : ""}
      </div></section>`;
  });
  const hasReads = available.some(r => r.effect === "read" && r.id !== programRight.id);
  const hasWrites = available.some(r => r.effect !== "read");
  const hasPresets = available.some(r => choice(r, text).access !== "individual");
  const shared = available.filter(r => r.scopes.includes("Mail.ReadWrite")).length > 1;
  return `<div class="access-picker" lang="${locale}" data-mixed="${text.mixed}" data-selected="${text.selected}"
    data-added="${text.added}" data-removed="${text.removed}"${prior.size ? " data-replacing=\"yes\"" : ""}>
    ${available.length ? `<p class="pick-intro">${hasReads ? escape(text.readNotice) : ""} ${hasWrites ? text.intro : ""}
      ${hasPresets ? `<span data-enhance hidden>${text.reset}</span>` : ""}</p>` : ""}
    ${sections.join("")}
    <p ${available.length ? "data-enhance " : ""}hidden data-tally role="status"></p>
    ${shared ? `<p class="pick-info">${text.shared}</p>` : ""}
    ${available.length ? `<p class="pick-info"><strong>${text.privacy}</strong> ${text.profile}</p>` : ""}
  </div>`;
};
