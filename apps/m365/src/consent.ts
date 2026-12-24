import type { BrokerOptions } from "@m365mcp/broker/src/oauth.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import { abilities, abilityScopes, levelFor, type Ability } from "@m365mcp/graph/src/abilities.ts";

type Copy = Record<"subtitle" | "pick" | "readAll" | "allOff" | "group" | "whole" | "off" | "read" | "change" | "send" | "settings" | "mine" | "sites" | "empty" | "sees" | "seesLocal" |
  "changes" | "sharing" | "unofficial" | "lasting" | "lastingHelp" | "lastingCheck" | "technical" | "receives" | "permissions" | "protocol", string> &
  { services: Record<string, [name: string, labels?: Record<string, string>]> };

const copy: Record<ReturnType<typeof localeFor>, Copy> = {
  en: {
    subtitle: "Outlook, Teams, OneDrive and more",
    pick: "Everything starts off. Ticking a row turns on all of it. Open a row to choose single abilities. Every choice includes reading that service.",
    readAll: "Read only", allOff: "Turn everything off", group: "What the app can use", whole: "everything",
    off: "Off", read: "read", change: "edit", send: "send", settings: "change settings", mine: "edit my files", sites: "edit SharePoint", empty: "Tick something first, or cancel.",
    sees: "The app and its AI can see whatever it reads.", seesLocal: "The local app can see whatever it reads.",
    changes: "It can do what you allow without asking you again.", sharing: "Sharing can include public links where your organization allows them.", unofficial: "Not affiliated with Microsoft.",
    lasting: "Disconnecting and expiry",
    lastingHelp: "Access ends after 30 days unused, or 90 days at most. To end it sooner, disconnect in your app or ask whoever runs this connector. Removing the app alone may leave access on. Connecting again with less turned on leaves earlier connections active. Invitations, shared links and mail rules already made stay in place.",
    lastingCheck: "This connection check ends after 2 hours at most. Invitations, shared links and mail rules already made stay in place.",
    technical: "Technical details",
    receives: "The app also receives a stable account ID and, when available, your email and organization. Microsoft gives this connector one of three permission sets, and the connector blocks anything you leave off.",
    permissions: "Microsoft Graph permissions", protocol: "Sign-in and continued access also use",
    services: {
      mail: ["Mail", { edit: "Edit, delete and draft", send: "Send as you", settings: "Change settings, forwarding rules and automatic replies" }],
      calendar: ["Calendar", { edit: "Edit, delete and invite people" }],
      files: ["Files and SharePoint", { edit: "Edit, delete and share my files", sites: "Edit, delete and share any file I can edit, including SharePoint" }],
      teams: ["Teams chats and channels", { send: "Send as you and manage chats" }],
      meetings: ["Meetings, recordings and transcripts"], tasks: ["Tasks", { edit: "Edit and delete" }], contacts: ["Contacts", { edit: "Edit and delete" }],
      notes: ["OneNote and sticky notes", { edit: "Edit, delete and share" }], people: ["People in your organization"],
    },
  },
  es: {
    subtitle: "Outlook, Teams, OneDrive y más",
    pick: "Todo empieza desactivado. Marcar una fila activa todo lo que contiene. Abre una fila para elegir cada cosa por separado. Cada opción incluye leer ese servicio.",
    readAll: "Solo lectura", allOff: "Desactivar todo", group: "Lo que puede usar la aplicación", whole: "todo",
    off: "Desactivado", read: "leer", change: "editar", send: "enviar", settings: "cambiar la configuración", mine: "editar mis archivos", sites: "editar SharePoint", empty: "Marca algo primero, o cancela.",
    sees: "La aplicación y su IA pueden ver todo lo que lea.", seesLocal: "La aplicación local puede ver todo lo que lea.",
    changes: "Puede hacer lo que permitas sin volver a preguntarte.", sharing: "Compartir puede incluir enlaces públicos si tu organización lo permite.", unofficial: "Sin afiliación con Microsoft.",
    lasting: "Desconexión y caducidad",
    lastingHelp: "El acceso termina tras 30 días sin uso o a los 90 días como máximo. Para terminarlo antes, desconéctalo en tu aplicación o pídeselo a quien administra este conector. Quitar solo la aplicación puede dejar el acceso activo. Volver a conectar con menos cosas activadas no desactiva las conexiones anteriores. Las invitaciones, los enlaces compartidos y las reglas de correo ya creados siguen vigentes.",
    lastingCheck: "Esta comprobación de conexión termina en 2 horas como máximo. Las invitaciones, los enlaces compartidos y las reglas de correo ya creados siguen vigentes.",
    technical: "Detalles técnicos",
    receives: "La aplicación también recibe un identificador estable de tu cuenta y, cuando están disponibles, tu correo y organización. Microsoft da a este conector uno de tres conjuntos de permisos, y el conector bloquea lo que dejes desactivado.",
    permissions: "Permisos de Microsoft Graph", protocol: "Para iniciar sesión y mantener el acceso también se usan",
    services: {
      mail: ["Correo", { edit: "Editar, eliminar y redactar borradores", send: "Enviar en tu nombre", settings: "Cambiar la configuración, las reglas de reenvío y las respuestas automáticas" }],
      calendar: ["Calendario", { edit: "Editar, eliminar e invitar a personas" }],
      files: ["Archivos y SharePoint", { edit: "Editar, eliminar y compartir mis archivos", sites: "Editar, eliminar y compartir cualquier archivo que yo pueda editar, incluido SharePoint" }],
      teams: ["Chats y canales de Teams", { send: "Enviar en tu nombre y administrar chats" }],
      meetings: ["Reuniones, grabaciones y transcripciones"], tasks: ["Tareas", { edit: "Editar y eliminar" }], contacts: ["Contactos", { edit: "Editar y eliminar" }],
      notes: ["OneNote y notas rápidas", { edit: "Editar, eliminar y compartir" }], people: ["Personas de tu organización"],
    },
  },
  ja: {
    subtitle: "Outlook、Teams、OneDrive など",
    pick: "最初はすべてオフです。行にチェックを入れると、その内容がすべてオンになります。行を開くと、個別に選べます。どの項目にも、そのサービスの読み取りが含まれます。",
    readAll: "読み取りのみ", allOff: "すべてオフ", group: "アプリが使えるもの", whole: "すべて",
    off: "オフ", read: "読み取り", change: "編集", send: "送信", settings: "設定の変更", mine: "自分のファイルの編集", sites: "SharePoint の編集", empty: "先に何かにチェックを入れるか、キャンセルしてください。",
    sees: "アプリとその AI は、読み取った内容をすべて見ることができます。", seesLocal: "ローカルアプリは、読み取った内容をすべて見ることができます。",
    changes: "許可した操作は、再確認なしで行われます。", sharing: "組織が許可している場合、共有には公開リンクも含まれます。", unofficial: "Microsoft とは提携していません。",
    lasting: "接続の解除と有効期限",
    lastingHelp: "アクセスは、30 日間使われない場合、または最長 90 日で終了します。それより早く終了するには、アプリで接続を解除するか、このコネクタの管理者に依頼してください。アプリを削除するだけでは、アクセスが続く場合があります。オンにする項目を減らして接続し直しても、以前の接続は有効なままです。作成済みの招待、共有リンク、メールのルールは残ります。",
    lastingCheck: "この接続確認は最長 2 時間で終了します。作成済みの招待、共有リンク、メールのルールは残ります。",
    technical: "技術的な詳細",
    receives: "アプリは、固定のアカウント ID と、取得できた場合はメールアドレスと組織名も受け取ります。Microsoft はこのコネクタに 3 種類の権限セットのいずれかを付与し、オフにした項目はコネクタがブロックします。",
    permissions: "Microsoft Graph の権限", protocol: "サインインとアクセスの継続に使用するその他の権限:",
    services: {
      mail: ["メール", { edit: "編集、削除、下書きの作成", send: "あなたの名前で送信", settings: "設定、転送ルール、自動応答の変更" }],
      calendar: ["予定表", { edit: "編集、削除、出席者の招待" }],
      files: ["ファイルと SharePoint", { edit: "自分のファイルの編集、削除、共有", sites: "SharePoint を含む、編集できるすべてのファイルの編集、削除、共有" }],
      teams: ["Teams のチャットとチャネル", { send: "あなたの名前での送信とチャットの管理" }],
      meetings: ["会議、録画、文字起こし"], tasks: ["タスク", { edit: "編集と削除" }], contacts: ["連絡先", { edit: "編集と削除" }],
      notes: ["OneNote と付箋", { edit: "編集、削除、共有" }], people: ["組織のユーザー"],
    },
  },
};

export const subtitle = (language: string | null) => copy[localeFor(language)].subtitle;

// English names, for telling an agent what the user left off.
export function abilityName(ability: Ability) {
  const [service, action] = ability.split(".") as [string, string];
  const [name, labels] = copy.en.services[service]!;
  return name + ": " + (labels?.[action] ?? "Read");
}

// The page says that every choice includes reading. Its script ticks Read, and this covers a browser without it.
export const resolve: BrokerOptions["resolve"] = chosen => {
  if (!chosen.length || !chosen.every(value => (abilities as string[]).includes(value))) return;
  const wanted = (chosen as Ability[]).flatMap(ability => [ability.split(".")[0] + ".read" as Ability, ability]);
  // Microsoft's permission for sites also covers the person's own files.
  if (wanted.includes("files.sites")) wanted.push("files.edit");
  const selected = abilities.filter(ability => wanted.includes(ability));
  return { level: levelFor(selected), selected };
};

const code = (id: string) => "<code>" + escape(id) + "</code>";
const title = (word: string) => word[0]!.toUpperCase() + word.slice(1);

export const renderChoices: BrokerOptions["renderChoices"] = (levels, { language, check, empty, details }) => {
  const text = copy[localeFor(language)];
  const offered = abilities.filter(ability => levels.some(({ id }) => id === levelFor([ability])));
  const services = Map.groupBy(offered, ability => ability.split(".")[0]!);
  const label = (ability: Ability) => text.services[ability.split(".")[0]!]![1]?.[ability.split(".")[1]!] ?? title(text.read);
  const box = (ability: Ability) => `<input type="checkbox" name="choice" value="${ability}" data-word="${word(ability)}">`;
  // A closed row names what is on, so mailbox settings and SharePoint sites never hide behind "edit".
  const word = (ability: Ability) => ability === "mail.settings" ? text.settings : ability === "files.edit" ? text.mine : ability === "files.sites" ? text.sites
    : ability.endsWith(".read") ? text.read : ability.endsWith(".send") ? text.send : text.change;
  const rows = [...services].map(([service, list]) => {
    const name = text.services[service]![0];
    if (list.length === 1) return `<div class="svc"><label class="one">${box(list[0]!)}<span>${name}</span><span class="state">${title(text.read)}</span></label></div>`;
    return `<div class="svc"><input type="checkbox" class="all" aria-label="${name}: ${text.whole}" aria-describedby="${service}-state" hidden>
      <details><summary><span>${name}</span><span class="state" id="${service}-state"></span></summary>
        <div class="more" role="group" aria-label="${name}">${list.map(ability => `<label>${box(ability)}${label(ability)}</label>`).join("")}</div></details></div>`;
  });
  return `<p class="pick" id="pick">${text.pick}</p>
    <p class="quick" hidden><button type="button" data-quick="read">${text.readAll}</button><button type="button" data-quick="off">${text.allOff}</button></p>
    <p class="empty" role="alert" tabindex="-1"><span${empty ? "" : " hidden"}>${text.empty}</span></p>
    <div class="services" role="group" aria-label="${text.group}" aria-describedby="pick" data-off="${text.off}">${rows.join("")}</div>
    <p class="notes">${check ? text.seesLocal : text.sees} ${text.changes} ${text.sharing} ${text.unofficial}</p>
    <details><summary>${text.lasting}</summary><p>${check ? text.lastingCheck : text.lastingHelp}</p></details>
    <details class="technical"><summary>${text.technical}</summary>${details}<p>${text.receives}</p>
      <dl><dt>${text.permissions}</dt><dd></dd>${offered.map(ability => `<dt>${text.services[ability.split(".")[0]!]![0]}: ${label(ability)}</dt><dd>${abilityScopes[ability].map(code).join(" ")}</dd>`).join("")}</dl>
      <p>${text.protocol} ${["openid", "profile", "offline_access", "User.Read"].map(code).join(" ")}</p></details>`;
};

const js = `(() => {
  const form = document.querySelector("form"), rows = [...form.querySelectorAll(".svc")], words = form.querySelector(".services").dataset;
  const list = new Intl.ListFormat(document.documentElement.lang, { type: "conjunction" }), empty = form.querySelector(".empty span");
  const boxes = row => [...row.querySelectorAll("[name=choice]")];
  function show() {
    for (const row of rows) {
      const all = boxes(row), on = all.filter(box => box.checked), master = row.querySelector(".all"), state = row.querySelector(".state");
      if (master) { master.checked = on.length === all.length; master.indeterminate = on.length > 0 && on.length < all.length; }
      state.textContent = on.length ? list.format(on.map(box => box.dataset.word)) : words.off;
      row.classList.toggle("on", on.length > 0);
    }
  }
  form.addEventListener("change", event => {
    const row = event.target.closest(".svc");
    if (!row) return;
    empty.hidden = true;
    const [read, ...more] = boxes(row), sites = row.querySelector("[value='files.sites']");
    // Editing SharePoint includes editing your own files.
    if (sites && event.target === sites && sites.checked) more[0].checked = true;
    if (sites && event.target === more[0] && !more[0].checked) sites.checked = false;
    if (event.target.matches(".all")) {
      for (const box of [read, ...more]) box.checked = event.target.checked;
      if (event.target.checked) row.querySelector("details").open = true;
    } else if (event.target === read) { if (!read.checked) for (const box of more) box.checked = false; }
    // Editing or sending always includes reading.
    else if (event.target.checked) read.checked = true;
    show();
  });
  for (const button of form.querySelectorAll("[data-quick]")) button.addEventListener("click", () => {
    const reading = button.dataset.quick === "read";
    for (const box of form.querySelectorAll("[name=choice]")) box.checked = reading && box.value.endsWith(".read");
    empty.hidden = true;
    show();
  });
  for (const element of form.querySelectorAll(".all,.quick")) element.hidden = false;
  form.classList.add("live");
  show();
  // The first submit uses up this page. A second would only show an error.
  let sent = false;
  form.addEventListener("submit", event => {
    if (sent) return event.preventDefault();
    if (event.submitter?.value === "allow" && !form.querySelector("[name=choice]:checked")) {
      event.preventDefault();
      empty.hidden = false;
      empty.parentElement.focus();
      return;
    }
    sent = true;
    form.setAttribute("aria-busy", "true");
  });
  addEventListener("pageshow", event => { show(); if (event.persisted) { sent = false; form.removeAttribute("aria-busy"); } });
})();`;

const css = `
.content>p.pick{color:var(--ink)}
.content>.quick{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}
.quick button{min-height:36px;padding:6px 14px;border:1px solid var(--line);border-radius:18px;background:var(--surface);color:var(--ink);font-size:.875rem;font-weight:600;cursor:pointer}
.quick button:hover{border-color:var(--muted);background:var(--subtle)}
.content>.services{margin-top:12px;border:1px solid var(--line);border-radius:10px}
.svc{position:relative}
.svc+.svc{border-top:1px solid var(--line)}
.svc input{flex:none;width:20px;height:20px;margin:0;accent-color:var(--accent);cursor:pointer}
.svc .all{position:absolute;left:14px;top:15px;z-index:1}
.svc details{border:0;background:none;font-size:inherit}
.svc summary,.svc .one{display:flex;align-items:center;gap:12px;min-height:50px;padding:10px 14px;color:var(--ink);font-weight:600;line-height:1.3;cursor:pointer;list-style:none}
.svc summary::-webkit-details-marker{display:none}
.live .svc summary{padding-left:46px}
.svc summary:hover{text-decoration:none;background:var(--subtle)}
.state{margin-left:auto;text-align:right;font-size:.875rem;font-weight:450;color:var(--muted)}
.svc summary span,.svc .one span{overflow-wrap:normal}
.svc:not(.on) .state{white-space:nowrap}
.state::first-letter{text-transform:uppercase}
.on .state{color:var(--accent);font-weight:600}
.svc summary::after{content:"";flex:none;width:8px;height:8px;margin:0 4px;border:solid var(--muted);border-width:0 2px 2px 0;transform:rotate(-45deg);transition:transform .15s}
.svc details[open] summary::after{transform:rotate(45deg)}
.svc .one .state{margin-right:28px}
.more{display:grid;gap:2px;padding:0 14px 10px 46px}
.more label{display:flex;align-items:center;gap:10px;min-height:36px;font-size:.9375rem;line-height:1.3;cursor:pointer}
.content>.empty{margin-top:8px;color:var(--danger);font-weight:600}
.content>p.notes{font-size:.875rem}
.technical dd code{display:inline-block;margin-right:6px}
form[aria-busy] .actions button{opacity:.6;cursor:progress}
@media (pointer:coarse){.more label,.quick button{min-height:44px}}
@media (forced-colors:active){.svc summary::after{border-color:CanvasText}}
`;
export const choiceAssets = { css, js };
