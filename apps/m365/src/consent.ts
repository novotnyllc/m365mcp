import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { language, localizedLabel } from "./discovery.ts";
import { programRight } from "./program-policy.ts";

const notices = {
  en: {
    profile: "The client and its model can see your account identifier, name, email, organization and requested mail results when available. Account identifiers remain the same after reconnecting.",
    shared: "Several choices use Mail.ReadWrite. Keeping any one of them requires that permission. Only the actions you select are enabled.",
    program: programRight.description,
    pending: "Requires administrator approval",
  },
  es: {
    profile: "El cliente y su modelo pueden ver el identificador de tu cuenta, tu nombre, correo electrónico, organización y resultados de correo solicitados si están disponibles. El identificador se mantiene al volver a conectarte.",
    shared: "Varias opciones usan Mail.ReadWrite. Conservar cualquiera de ellas requiere ese permiso. Solo se habilitan las acciones seleccionadas.",
    program: "Selecciona también Leer correo. Esta opción por sí sola no da acceso al correo. Los cambios requieren permisos y aprobación por separado.",
    pending: "Requiere aprobación del administrador",
  },
  ja: {
    profile: "クライアントとそのモデルには、アカウント識別子、利用可能な名前、メールアドレス、組織名、要求されたメールの結果が表示されます。再接続しても識別子は変わりません。",
    shared: "複数の操作で Mail.ReadWrite を使用します。いずれかを維持するにはこの権限が必要です。選択した操作だけが有効になります。",
    program: "「メールの読み取り」も選択してください。この項目だけではメールにアクセスできません。変更には別途の権限と承認が必要です。",
    pending: "管理者の承認が必要です",
  },
};

function escape(value: string) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

export const renderChoices: NonNullable<BrokerOptions["renderChoices"]> = (_, rights, context) => {
  const locale = language(context.language?.split(/[,;]/)[0]?.trim());
  const notice = notices[locale];
  const shared = rights.filter(r => r.scopes.includes("Mail.ReadWrite")).length > 1
    ? `<p lang="${locale}">${notice.shared}</p>` : "";
  const choices = rights.map(right => {
    const program = right.id === programRight.id;
    if (program && !rights.some(r => r.id === "mail.read")) return "";
    const description = program ? notice.program : right.description;
    const scopes = right.scopes.length ? ` <code>${escape(right.scopes.join(" "))}</code>` : "";
    const checked = context.selected.includes(right.id) ? " checked" : "";
    return `<p><label><input type="checkbox" name="right" value="${escape(right.id)}"${checked}>
      <strong lang="${locale}">${escape(localizedLabel(right, locale))}</strong>
      ${escape(description)}${scopes}</label></p>`;
  });
  const pending = context.pending.map(right =>
    `<p lang="${locale}">${escape(localizedLabel(right, locale))} — ${notice.pending}</p>`);
  return `<p lang="${locale}">${notice.profile}</p>${shared}${choices.join("")}${pending.join("")}`;
};
