import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import type { LevelName } from "@m365mcp/graph/src/scopes.ts";

type Level = { name: string; does: string; tag?: string };
type Copy = Record<"subtitle" | "unofficial" | "legend" | "permissions" | "protocol" | "sees" | "seesLocal" | "after" |
  "lasting" | "lastingHelp" | "lastingCheck", string> & { levels: Record<LevelName, Level> };

const copy: Record<ReturnType<typeof localeFor>, Copy> = {
  en: {
    subtitle: "Outlook, Teams, OneDrive and more", unofficial: "Not affiliated with Microsoft.",
    legend: "Access level", permissions: "Microsoft Graph permissions",
    protocol: "Sign-in and continued access also use",
    levels: {
      "read-only": { name: "Read-only", does: "Can read and search data you can access, including shared mail, files, Teams conversations, recordings, transcripts and organization profiles. Uses read requests and built-in searches only." },
      standard: { name: "Standard", tag: "Can share and invite", does: "Everything in Read-only, plus create, edit and delete mail, events, files, contacts, tasks and notes, and draft email. Calendar changes can send invitations. Files and notebooks can be shared, including by public link where allowed." },
      elevated: { name: "Elevated", tag: "Can send as you", does: "Everything in Standard, plus send email and Teams messages as you, change mailbox rules that can forward future mail, and edit or delete documents and list items on SharePoint sites you can edit." },
    },
    sees: "The app and its AI model can see the data returned, a stable account ID and, when available, your email and organization. The connector does not ask again before each action.",
    seesLocal: "The local app can see the data returned, a stable account ID and, when available, your email and organization. The connector does not ask again before each action.",
    after: "Connect authorizes the selected level, and Microsoft may finish without another prompt. Cancel returns to the app without granting access.",
    lasting: "Disconnecting and expiry",
    lastingHelp: "Reconnecting at a lower level leaves earlier connections active. Revoke the old connection in your app or ask the operator. Removing it locally may leave access active. Access expires after 30 days unused or 90 days at most. Revoking access leaves sent invitations, shared links and forwarding rules in place.",
    lastingCheck: "This connection check ends after 2 hours at most. Revoking access leaves sent invitations, shared links and forwarding rules in place.",
  },
  es: {
    subtitle: "Outlook, Teams, OneDrive y más", unofficial: "Sin afiliación con Microsoft.",
    legend: "Nivel de acceso", permissions: "Permisos de Microsoft Graph",
    protocol: "Para iniciar sesión y mantener el acceso también se usan",
    levels: {
      "read-only": { name: "Solo lectura", does: "Puede leer y buscar los datos a los que tienes acceso, incluidos correo compartido, archivos, conversaciones de Teams, grabaciones, transcripciones y perfiles de la organización. Solo usa solicitudes de lectura y búsquedas integradas." },
      standard: { name: "Estándar", tag: "Puede compartir e invitar", does: "Todo lo de Solo lectura y, además, crear, editar y eliminar correo, eventos, archivos, contactos, tareas y notas, y redactar borradores de correo. Los cambios en el calendario pueden enviar invitaciones. Los archivos y blocs de notas se pueden compartir, incluso mediante enlace público si está permitido." },
      elevated: { name: "Elevado", tag: "Puede enviar en tu nombre", does: "Todo lo de Estándar y, además, enviar correo y mensajes de Teams en tu nombre, cambiar reglas del buzón que pueden reenviar el correo futuro, y editar o eliminar documentos y elementos de listas en los sitios de SharePoint que puedes editar." },
    },
    sees: "La aplicación y su modelo de IA pueden ver los datos devueltos, un identificador estable de tu cuenta y, cuando están disponibles, tu correo y organización. El conector no vuelve a preguntar antes de cada acción.",
    seesLocal: "La aplicación local puede ver los datos devueltos, un identificador estable de tu cuenta y, cuando están disponibles, tu correo y organización. El conector no vuelve a preguntar antes de cada acción.",
    after: "Conectar autoriza el nivel seleccionado, y Microsoft puede terminar sin pedir nada más. Cancelar vuelve a la aplicación sin conceder acceso.",
    lasting: "Desconexión y caducidad",
    lastingHelp: "Volver a conectar con un nivel inferior no desactiva las conexiones anteriores. Revoca la conexión anterior en tu aplicación o pide al administrador del conector que lo haga. Eliminarla solo del dispositivo puede dejar el acceso activo. El acceso caduca tras 30 días sin uso o 90 días como máximo. Las invitaciones enviadas, los enlaces compartidos y las reglas de reenvío siguen vigentes.",
    lastingCheck: "Esta comprobación de conexión termina en 2 horas como máximo. Las invitaciones enviadas, los enlaces compartidos y las reglas de reenvío siguen vigentes.",
  },
  ja: {
    subtitle: "Outlook、Teams、OneDrive など", unofficial: "Microsoft とは提携していません。",
    legend: "アクセスレベル", permissions: "Microsoft Graph の権限",
    protocol: "サインインとアクセスの継続に使用するその他の権限:",
    levels: {
      "read-only": { name: "読み取り専用", does: "アクセスできるデータを読み取り、検索できます。共有メール、ファイル、Teams の会話、録画、文字起こし、組織のプロフィールを含みます。使用するのは読み取り要求と組み込みの検索だけです。" },
      standard: { name: "標準", tag: "共有・招待が可能", does: "読み取り専用の内容すべてに加えて、メール、予定、ファイル、連絡先、タスク、ノートの作成、編集、削除と、メールの下書きができます。予定表を変更すると招待が送信される場合があります。ファイルとノートブックは共有でき、許可されていれば公開リンクも使えます。" },
      elevated: { name: "高権限", tag: "あなたの名前で送信可能", does: "標準の内容すべてに加えて、あなたの名前でメールと Teams メッセージを送信し、今後のメールを転送できるメールボックスのルールを変更し、あなたが編集できる SharePoint サイトのドキュメントとリスト項目を編集または削除できます。" },
    },
    sees: "アプリとその AI モデルは、返されたデータ、固定のアカウント ID、取得できた場合はメールアドレスと組織名を確認できます。コネクタが操作のたびに確認を求めることはありません。",
    seesLocal: "ローカルアプリは、返されたデータ、固定のアカウント ID、取得できた場合はメールアドレスと組織名を確認できます。コネクタが操作のたびに確認を求めることはありません。",
    after: "「接続」を押すと、選択したレベルが承認されます。Microsoft での手続きは自動で完了する場合があります。「キャンセル」を押すと、アクセスを許可せずにアプリに戻ります。",
    lasting: "接続の解除と有効期限",
    lastingHelp: "低いレベルで接続し直しても、以前の接続は有効なままです。アプリで以前の接続のアクセス権を取り消すか、コネクタの管理者に依頼してください。端末から削除するだけではアクセスが続く場合があります。30 日間使用しない場合、または最長 90 日で期限が切れます。送信済みの招待、共有リンク、転送ルールは残ります。",
    lastingCheck: "この接続確認は最長 2 時間で終了します。送信済みの招待、共有リンク、転送ルールは残ります。",
  },
};

export const subtitle = (language: string | null) => copy[localeFor(language)].subtitle;

const code = (id: string) => "<code>" + escape(id) + "</code>";

export const renderChoices: BrokerOptions["renderChoices"] = (levels, { language, check }) => {
  const text = copy[localeFor(language)];
  const options = levels.map(({ id, scopes }, i) => {
    const { name, tag, does } = text.levels[id as LevelName];
    // The list stays outside the label, so opening it never changes the selection.
    return `<div class="level"><label><input type="radio" name="level" value="${escape(id)}"${i ? "" : " checked"}>
      <span><strong>${name}</strong>${tag ? " <em>" + tag + "</em>" : ""}<span>${does}</span></span></label>
      <details><summary>${text.permissions} (${scopes.length})</summary>
        <ul>${scopes.map(scope => "<li>" + code(scope) + "</li>").join("")}</ul>
        <p>${text.protocol} ${["openid", "profile", "offline_access"].map(code).join(" ")}</p></details></div>`;
  });
  return `<fieldset class="levels"><legend>${text.legend}</legend>${options.join("")}</fieldset>
    <p>${check ? text.seesLocal : text.sees}</p><p>${text.after} ${text.unofficial}</p>
    <details><summary>${text.lasting}</summary><p>${check ? text.lastingCheck : text.lastingHelp}</p></details>`;
};

// The first submit uses up this page. A second would only show an error.
const js = `(() => {
  const form = document.querySelector("form");
  let sent = false;
  form.addEventListener("submit", event => {
    if (sent) return event.preventDefault();
    sent = true;
    form.setAttribute("aria-busy", "true");
  });
  addEventListener("pageshow", event => { if (event.persisted) { sent = false; form.removeAttribute("aria-busy"); } });
})();`;

const css = `
.levels{min-width:0;margin:0;padding:0;border:0}
.levels legend{padding:0;font-size:.875rem;font-weight:600}
.level{margin-top:8px;border:1px solid var(--line);border-radius:10px}
.level:has(:checked){border-color:var(--accent);background:color-mix(in srgb,var(--accent) 6%,var(--surface))}
.level label{display:flex;align-items:flex-start;gap:12px;padding:14px 16px;cursor:pointer}
.level input{flex:none;width:20px;height:20px;margin:2px 0;accent-color:var(--accent);cursor:pointer}
.level label span span{display:block;margin-top:3px;font-size:.875rem;color:var(--muted)}
.level strong{margin-right:6px}
.level em{display:inline-block;padding:0 6px;border:1px solid;border-radius:5px;font-size:.8125rem;font-style:normal;font-weight:600;color:var(--warn)}
.level details{margin:-8px 16px 8px 48px;border:0;background:none}
.level summary{width:fit-content;padding:6px 0}
.level details p{padding:0 0 6px}
.level ul{display:flex;flex-wrap:wrap;gap:2px 14px;padding:0 0 6px;list-style:none}
.content>.levels~p{font-size:.875rem}
form[aria-busy] .actions button{opacity:.6;cursor:progress}
@media (forced-colors:active){.level:has(:checked){outline:2px solid Highlight;outline-offset:-2px}}
`;
export const choiceAssets = { css, js };
