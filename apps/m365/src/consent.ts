import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { checkName } from "@m365mcp/broker/src/clients.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import { groups, entry, type Area } from "./scopes.ts";
import { pickerChevron, workloadIcon } from "./workload-icons.ts";

export { choiceAssets } from "./picker.ts";

const copy = {
  en: {
    subtitle: "Outlook, Teams, OneDrive and more", unofficial: "Not affiliated with Microsoft.", search: "Filter permissions", empty: "No matching permissions", selected: "Selected",
    read: "Read", shared: "Broader read", write: "Change", send: "Send",
    request: "Your selections tell the connector which permissions to request.",
    notice: "Microsoft may also grant previously approved permissions, even if unchecked. The client can use all granted permissions, including changing data and sending messages, without a second confirmation here.",
    duration: "Access continues until you disconnect or it expires.",
    profile: "can see your results and stable account ID. Tool descriptions include your available email and organization.",
    model: "and its model", readOnly: "Read only", everything: "Everything",
  },
  es: {
    subtitle: "Outlook, Teams, OneDrive y más", unofficial: "Sin afiliación con Microsoft.", search: "Filtrar permisos", empty: "No hay permisos que coincidan", selected: "Selección",
    read: "Lectura", shared: "Lectura amplia", write: "Cambios", send: "Envío",
    request: "El conector solicita los permisos que marques.",
    notice: "Microsoft también puede conceder permisos aprobados anteriormente, aunque no los marques. El cliente puede usar todos los permisos concedidos, incluso para modificar datos y enviar mensajes, sin otra confirmación aquí.",
    duration: "El acceso continúa hasta que desconectes la cuenta o caduque.",
    profile: "tiene acceso a los resultados y al identificador estable de tu cuenta. Las descripciones de las herramientas incluyen tu correo y organización cuando están disponibles.",
    model: "junto con su modelo", readOnly: "Solo lectura", everything: "Todo",
  },
  ja: {
    subtitle: "Outlook、Teams、OneDrive など", unofficial: "Microsoft とは提携していません。", search: "権限を絞り込む", empty: "一致する権限はありません", selected: "選択済み",
    read: "読み取り", shared: "広範な読み取り", write: "変更", send: "送信",
    request: "コネクタはチェックした権限を要求します。",
    notice: "チェックしていなくても、以前承認された権限が Microsoft から付与される場合があります。クライアントは、データの変更やメッセージの送信を含め、付与されたすべての権限をここで再確認せずに使用できます。",
    duration: "接続を解除するか期限が切れるまでアクセスが続きます。",
    profile: "は結果と固定のアカウント ID を確認できます。ツールの説明には、取得できたメールアドレスと組織名が含まれます。",
    model: "とそのモデル", readOnly: "読み取りのみ", everything: "すべて",
  },
};

export const subtitle = (language: string | null) => copy[localeFor(language)].subtitle;

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, scopes, context) => {
  const locale = localeFor(context.language);
  const i = locale === "ja" ? 2 : locale === "es" ? 1 : 0;
  const text = copy[locale];
  const client = context.clientName;
  const audience = [escape(client), ...(client === checkName ? [] : [text.model]), text.profile].join(i === 2 ? "" : " ");
  const areas = Map.groupBy(scopes, scope => entry(scope.id).area);
  const blocks = (Object.keys(groups) as Area[]).map(area => {
    const available = areas.get(area);
    if (!available) return "";
    const title = groups[area][i];
    const rows = available.map(({ id }) => {
      const item = entry(id);
      return `<label class="scope-row" data-mode="${item.mode}">
        <input type="checkbox" name="scope" value="${escape(id)}">
        <span><span class="scope-name"><code>${escape(id)}</code><span class="scope-mode">${text[item.mode]}</span></span>
          <span class="scope-info">${escape(item.text[i])}</span></span>
      </label>`;
    });
    const modes = available.map(({ id }) => /^(read|shared)$/.test(entry(id).mode));
    const pick = (kind: string, label: string) =>
      `<button type="button" data-pick="${kind}" aria-pressed="false" aria-label="${title}: ${label}">${label}</button>`;
    const picks = (modes.includes(true) && modes.includes(false) ? pick("read", text.readOnly) : "") + pick("all", text.everything);
    if (available.length === 1 && area === "account") return rows.join("");
    return `<details${areas.size === 1 ? " open" : ""}>
      <summary>${workloadIcon(area)}<strong>${title}</strong>
        <span data-count hidden></span><span class="scope-picks" hidden>${picks}</span>${pickerChevron}</summary>
      ${rows.join("")}</details>`;
  });
  return `<section class="scope-picker">
    <p class="warning"><strong>${text.request}</strong> ${text.notice}</p>
    <p class="scope-audience">${audience} ${text.duration} ${text.unofficial}</p>
    <div class="scope-filter" hidden>
      <input type="search" placeholder="${text.search}" aria-label="${text.search}" autocomplete="off">
      <span role="status" aria-atomic="true">${text.selected} <b></b></span>
    </div>
    <p data-empty role="status" hidden>${text.empty}</p>
    ${blocks.join("")}
  </section>`;
};
