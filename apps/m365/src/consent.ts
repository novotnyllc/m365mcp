import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { language, localizedLabel } from "./discovery.ts";

const notices = {
  en: {
    profile: "The client and its model can see your account identifier, name, email, organization and requested mail results when available. Account identifiers remain the same after reconnecting.",
    pending: "Requires administrator approval",
  },
  es: {
    profile: "El cliente y su modelo pueden ver el identificador de tu cuenta, tu nombre, correo electrónico, organización y resultados de correo solicitados si están disponibles. El identificador se mantiene al volver a conectarte.",
    pending: "Requiere aprobación del administrador",
  },
  ja: {
    profile: "クライアントとそのモデルには、アカウント識別子、利用可能な名前、メールアドレス、組織名、要求されたメールの結果が表示されます。再接続しても識別子は変わりません。",
    pending: "管理者の承認が必要です",
  },
};

function escape(value: string) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, rights, context) => {
  const locale = language(context.language?.split(/[,;]/)[0]?.trim());
  const notice = notices[locale];
  const choices = rights.map(right => {
    const checked = context.selected.includes(right.id) ? " checked" : "";
    return `<p><label><input type="checkbox" name="right" value="${escape(right.id)}"${checked}>
      <strong lang="${locale}">${escape(localizedLabel(right, locale))}</strong>
      ${escape(right.description)} <code>${escape(right.scopes.join(" "))}</code></label></p>`;
  });
  const pending = context.pending.map(right =>
    `<p lang="${locale}">${escape(localizedLabel(right, locale))} — ${notice.pending}</p>`);
  return `<p lang="${locale}">${notice.profile}</p>${choices.join("")}${pending.join("")}`;
};
