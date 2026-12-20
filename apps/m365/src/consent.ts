import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { clientName } from "@m365mcp/broker/src/clients.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import { groups, entry, type Area } from "./scopes.ts";
import { pickerChevron, workloadIcon } from "./workload-icons.ts";

export { choiceAssets } from "./picker.ts";

const copy = {
  en: {
    subtitle: "For Microsoft 365", search: "Filter permissions", empty: "No matching permissions", selected: "Selected",
    read: "Read", shared: "Broader read", write: "Change", send: "Send",
    notice: "Choose only what you need. Access continues until you disconnect or it expires. Changes and messages go through immediately, without a second confirmation here.",
    profile: "can see your results and stable account ID. Tool descriptions include your available name, email and organization.",
    model: "and its model",
  },
  es: {
    subtitle: "Para Microsoft 365", search: "Filtrar permisos", empty: "No hay permisos que coincidan", selected: "Selección",
    read: "Lectura", shared: "Lectura amplia", write: "Cambios", send: "Envío",
    notice: "Elige solo lo necesario. El acceso continúa hasta que desconectes la cuenta o caduque. Los cambios y envíos se realizan de inmediato, sin otra confirmación aquí.",
    profile: "tiene acceso a los resultados y al identificador estable de tu cuenta. Las descripciones de las herramientas incluyen tu nombre, correo y organización cuando están disponibles.",
    model: "junto con su modelo",
  },
  ja: {
    subtitle: "Microsoft 365 向け", search: "権限を絞り込む", empty: "一致する権限はありません", selected: "選択済み",
    read: "読み取り", shared: "広範な読み取り", write: "変更", send: "送信",
    notice: "必要な権限だけを選んでください。接続を解除するか期限が切れるまでアクセスが続きます。変更や送信はここで再確認せずにすぐ実行されます。",
    profile: "は結果と固定のアカウント ID を確認できます。ツールの説明には、取得できた名前、メールアドレス、組織名が含まれます。",
    model: "とそのモデル",
  },
};

export const subtitle = (language: string | null) => copy[localeFor(language)].subtitle;

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, scopes, context) => {
  const locale = localeFor(context.language);
  const i = locale === "ja" ? 2 : locale === "es" ? 1 : 0;
  const text = copy[locale];
  const client = context.clientName ?? clientName;
  const audience = [escape(client), ...(client === clientName ? [text.model] : []), text.profile].join(i === 2 ? "" : " ");
  const selected = new Set(context.selected);
  const areas = Map.groupBy(scopes, scope => entry(scope.id).area);
  const blocks = (Object.keys(groups) as Area[]).map(area => {
    const available = areas.get(area);
    if (!available) return "";
    const title = groups[area][i];
    const rows = available.map(({ id }) => {
      const item = entry(id);
      return `<label class="scope-row" data-mode="${item.mode}">
        <input type="checkbox" name="scope" value="${escape(id)}"${selected.has(id) ? " checked" : ""}>
        <span><span class="scope-name"><code>${escape(id)}</code><span class="scope-mode">${text[item.mode]}</span></span>
          <span class="scope-info">${escape(item.text[i])}</span></span>
      </label>`;
    });
    if (available.length === 1 && area === "account") return rows.join("");
    const count = available.filter(s => selected.has(s.id)).length;
    return `<details${areas.size === 1 || count ? " open" : ""}>
      <summary>${workloadIcon(area)}<strong>${title}</strong>
        <span data-count hidden></span>${pickerChevron}</summary>
      ${rows.join("")}</details>`;
  });
  return `<section class="scope-picker">
    <p>${text.notice}</p><p class="scope-audience">${audience}</p>
    <div class="scope-filter" hidden>
      <input type="search" placeholder="${text.search}" aria-label="${text.search}" autocomplete="off">
      <span role="status" aria-atomic="true">${text.selected} <b></b></span>
    </div>
    <p data-empty role="status" hidden>${text.empty}</p>
    ${blocks.join("")}
  </section>`;
};
