import { clientName as codex, checkName, opaque, requireValid, type ClientName } from './clients.ts';
import { localeFor, messages, type Messages } from './messages.ts';
export { localeFor } from './messages.ts';
import type { Identity } from './entra.ts';
import type { BrokerOptions } from './grants.ts';

export const browserSecurity = {
  'Content-Security-Policy': "default-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'",
  'X-Frame-Options': 'DENY',
  'Referrer-Policy': 'strict-origin',
  'X-Content-Type-Options': 'nosniff',
};

export function escape(value: string) {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
}

export function wantsHTML(request: Request) {
  const accept = request.headers.get('Accept')?.toLowerCase().split(',') ?? [];
  const quality = (type: string) => {
    const entry = accept.find(item => item.split(';')[0]?.trim() === type);
    return entry ? Number(/;\s*q=([^;]+)/.exec(entry)?.[1] ?? 1) : 0;
  };
  const html = quality('text/html');
  return html > 0 && html >= Math.max(quality('application/json'), quality('text/plain'));
}

const theme = `(() => {
  const key = 'broker.appearance';
  const root = document.documentElement;
  try {
    const saved = localStorage.getItem(key);
    if (saved === 'light' || saved === 'dark') root.dataset.theme = saved;
  } catch {}
  document.addEventListener('DOMContentLoaded', () => {
    const select = document.getElementById('appearance');
    select.value = root.dataset.theme;
    select.addEventListener('change', () => {
      if (!['system','light','dark'].includes(select.value)) return;
      root.dataset.theme = select.value;
      try { localStorage.setItem(key, select.value); } catch {}
    });
    select.parentElement.hidden = false;
  });
})();`;

const css = `
:root {
  color-scheme: light dark;
  --bg:light-dark(#f4f6f9,#101318);
  --surface:light-dark(#fff,#191e26);
  --subtle:light-dark(#f6f8fb,#212834);
  --ink:light-dark(#172234,#f1f4fa);
  --muted:light-dark(#536277,#b0bed0);
  --line:light-dark(#dce2ea,#374252);
  --accent:light-dark(#1357bb,#92bdff);
  --accent-ink:light-dark(#fff,#092650);
  --focus:light-dark(#0952c9,#a7ccff);
  --warn:light-dark(#784312,#ffcf92);
  --danger:light-dark(#af2539,#ffafba);
  --gutter:32px;
  font:100%/1.5 system-ui,"Segoe UI",sans-serif;
  background:var(--bg);
  color:var(--ink);
  scroll-padding-block:24px 112px;
}
:root[data-theme=light]{color-scheme:light}
:root[data-theme=dark]{color-scheme:dark}
*,*::before,*::after{box-sizing:border-box}
body{display:flex;min-height:100vh;min-height:100svh;margin:0;padding:clamp(18px,5vh,56px) 16px;overflow-wrap:anywhere}
[hidden]{display:none!important}
main{width:100%;max-width:548px;margin:auto;border:1px solid var(--line);border-radius:16px;background:var(--surface);
  box-shadow:0 2px 4px #111e3510,0 12px 36px #111e3509}
[data-stage=choices] main{max-width:840px}
[data-stage=review] main,[data-stage=confirm] main{max-width:700px}
.brand,.product,.appearance,.progress,.actions,.actions button,.account{display:flex;align-items:center}
.brand{flex-wrap:wrap;justify-content:space-between;gap:12px;padding:18px var(--gutter);border-bottom:1px solid var(--line)}
.product{flex:1 1 calc(6em + 42px);min-width:0;gap:10px;font-weight:650;letter-spacing:-.025em;font-size:1.0625rem}
svg{flex:none;display:block}
.product svg{color:var(--accent)}
.product small{display:block;font-size:.8125rem;line-height:1.3;font-weight:450;letter-spacing:normal;color:var(--muted)}
.appearance{flex:none;max-width:100%;position:relative;gap:4px;color:var(--muted);font-size:.875rem}
.appearance svg{position:absolute;pointer-events:none;left:10px}
.appearance select{cursor:pointer;min-height:40px;max-width:100%;padding:6px 4px 6px 33px;background:var(--surface);border:1px solid var(--line);border-radius:8px}
button,input,select{font:inherit;color:inherit}
input[type=checkbox]{accent-color:var(--accent);width:20px;height:20px;flex:none;margin:2px 0;cursor:pointer}
:focus-visible{outline:3px solid var(--focus);outline-offset:4px}
h1,h2,h3,p,ul,dl,dd,pre{margin:0}
h1{text-wrap:balance;font-size:clamp(1.5rem,4vw,1.875rem);line-height:1.2;letter-spacing:-.035em;font-weight:670}
h2{font-size:1.125rem;line-height:1.35;font-weight:650;letter-spacing:-.012em}
strong{font-weight:625}
.section{padding:28px var(--gutter)}
.progress{gap:10px;color:var(--muted);font-size:.8125rem;font-weight:550;margin-bottom:12px}
.steps{display:flex;gap:4px}
.steps i{width:19px;height:4px;border-radius:4px;background:var(--line)}
.steps .active{background:var(--accent)}
.account{margin-top:18px;gap:12px;background:var(--subtle);border-radius:10px;padding:14px}
.account svg{color:var(--muted)}
.account>div{flex:1;min-width:0}
.member{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:12px}
.account small{display:block;color:var(--muted);font-size:.8125rem}
.member strong{font-size:.9375rem}
.account bdi{display:inline-block;max-width:100%;vertical-align:bottom}
.content{margin-top:18px}
.content>:not(:first-child),.preview>:not(:first-child){margin-top:16px}
.content>p,.preview>p{color:var(--muted);font-size:.9375rem}
.content>p strong{color:var(--ink)}
.details,details{font-size:.875rem}
details{border:1px solid var(--line);border-radius:10px;background:var(--surface)}
summary{padding:12px 16px;cursor:pointer;color:var(--accent);font-weight:600}
summary:hover{text-decoration:underline}
details>dl,details>p{padding:0 16px 16px}
details>p{color:var(--muted)}
.account details{border:none;background:transparent;font-size:.8125rem}
.account summary{padding:6px 0 0}
.account .check{margin-top:8px}
.return{display:inline-block;background:var(--accent);color:var(--accent-ink);font-weight:600;padding:12px 18px;border-radius:8px}
.return:hover{text-decoration-thickness:2px}
.disclosure{padding:14px;border-radius:10px;background:var(--subtle);font-size:.9375rem;white-space:pre-line}
.account details>dl{padding:8px 0 0;grid-template-columns:auto minmax(0,1fr)}
.account details dd{font-family:ui-monospace,monospace;font-size:.75rem}
dl{display:grid;grid-template-columns:minmax(96px,30%) minmax(0,1fr);gap:10px 14px}
dt{color:var(--muted)}
dd{min-width:0}
code,pre{font-family:ui-monospace,"Cascadia Code",monospace;font-size:.875em;white-space:pre-wrap;overflow-wrap:anywhere}
pre{font:inherit;white-space:pre-wrap;tab-size:4}
.warning,.content>p.warning{
  color:var(--warn);background:color-mix(in srgb,var(--warn) 8%,var(--surface));
  border:1px solid color-mix(in srgb,var(--warn) 45%,var(--surface));padding:13px 15px;font-size:.9375rem;border-radius:8px}
.preview dl{display:block}
.preview dt{margin:16px 0 5px;color:var(--ink);font-size:.875rem}
.preview dd{padding:12px 14px;background:var(--subtle);border-radius:8px;border:1px solid var(--line)}
.preview>label,.option{display:flex;align-items:flex-start;gap:12px;cursor:pointer}
.preview>label{padding:10px 0}
.options,.permissions{list-style:none;padding:0;border:1px solid var(--line);border-radius:10px}
.options>li+li,.permissions>li+li{border-top:1px solid var(--line)}
.option,.permissions li{padding:15px 16px}
.option:hover{background:var(--subtle)}
.option:has(input:checked){background:color-mix(in srgb,var(--accent) 6%,var(--surface))}
.option span span,.permissions span,.option code{display:block;font-size:.875rem;color:var(--muted);margin-top:3px}
.option code{font-size:.8125rem}
.option:has(input:checked) strong{color:var(--accent)}
.review-section{--inset:16px}
.review-section>p{margin:12px 0 4px;font-weight:600;font-size:.9375rem}
.review-index h3{font-size:.9375rem;margin-top:12px}
.service-links{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,11rem),1fr));column-gap:14px}
.review-index a,.service-head a{display:flex;align-items:center;min-height:44px;padding-block:6px;
  font-size:.9375rem;font-weight:550;line-height:1.35;color:var(--accent);text-underline-offset:3px}
.review-index a:hover,.service-head a:hover{text-decoration-thickness:2px}
.review-index>a{border-top:1px solid var(--line)}
[data-stage=review] :is(a,[tabindex="-1"]){scroll-margin-block:14px}
.service-head{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:0 14px}
.service-head p{font-weight:600}
.service-group .service-head{padding:4px var(--inset);background:var(--subtle);border-radius:10px 10px 0 0}
.service-group .service-head h3{padding:6px 0}
.service-head small{display:block;margin-top:4px;font-size:.875rem}
.service-head a{font-size:.875rem}
.service-group{border:1px solid var(--line);border-radius:10px;margin-top:10px;font-size:1rem}
.service-group h3,.service-group summary{font-size:1rem;line-height:1.35;padding:12px var(--inset)}
.service-group h3,.service-group[open] summary{background:var(--subtle);border-radius:10px 10px 0 0}
.service-name{display:flex;align-items:center;gap:10px;font-weight:650}
.service-name svg{color:var(--accent)}
.service-group summary{display:grid;grid-template-columns:minmax(0,1fr) auto;column-gap:10px;list-style:none}
.service-group summary::-webkit-details-marker{display:none}
.service-group summary::after{content:"";grid-area:1/2;margin:5px 4px 0 0;width:9px;height:9px;
  border-right:2px solid;border-bottom:2px solid;transform:rotate(45deg)}
.service-group[open] summary::after{margin-top:9px;transform:rotate(225deg)}
.breakdown{margin-top:4px;color:var(--muted);font-weight:450;font-size:.875rem;line-height:1.5}
.service-group summary:has(svg) .breakdown{margin-left:32px}
.service-group h4{margin:0;padding:10px var(--inset) 0;font-size:.875rem;font-weight:600;color:var(--muted)}
.service-group ul+h4{border-top:1px solid var(--line)}
.service-group .permissions{border:none}
.service-group .permissions>li{padding:9px var(--inset) 12px;line-height:1.4}
.coverage{margin-top:10px;padding:8px 12px;background:var(--subtle);border-radius:6px;font-size:.875rem}
.coverage ul{padding-left:18px}
.coverage li{padding:3px 0 0}
.coverage em{color:var(--accent);font-style:normal;font-weight:600}
.permission-note{font-size:.9375rem}
.actions{justify-content:flex-end;gap:12px;padding:20px var(--gutter);border-top:1px solid var(--line);background:var(--surface);border-radius:0 0 16px 16px}
.actions button{min-height:44px;justify-content:center;padding:10px 18px;gap:10px;line-height:1.3;font-weight:600;
  font-size:.9375rem;border:1px solid var(--line);background:var(--surface);border-radius:8px;cursor:pointer}
.actions button[value=edit]{margin-right:auto;color:var(--accent);border-color:transparent}
.actions button[value=allow],.actions:not(:has(button[value=allow])) button[value=edit]{background:var(--accent);border-color:var(--accent);color:var(--accent-ink)}
.actions button.destructive{--accent:var(--danger);--accent-ink:light-dark(#fff,#48101b)}
.actions button:hover:not(:disabled),.appearance select:hover{border-color:var(--muted);background:var(--subtle)}
.actions button[value=allow]:hover:not(:disabled),.actions:not(:has(button[value=allow])) button[value=edit]:hover:not(:disabled){background:color-mix(in srgb,var(--accent) 85%,var(--ink));color:var(--accent-ink)}
.actions button:disabled{opacity:.6;cursor:not-allowed}
[data-stage=choices] .section :focus-visible{scroll-margin-block:12px 28px}
[data-stage=choices] .actions{position:sticky;bottom:0}
[data-stage=error] .progress{color:var(--danger)}
@media (max-width:540px){
  :root{--gutter:20px}
  body{padding:12px}
  .brand{padding-block:12px;gap:8px}
  .product{font-size:1rem;gap:7px;line-height:1.25}
  .product svg{width:26px}
  .appearance select{padding-left:6px}
  .appearance svg,.actions button>svg,.account svg{display:none}
  .actions{flex-wrap:wrap}
  .actions button{min-width:0;max-width:100%}
  .actions button[value=allow]{min-width:min(130px,100%)}
  .section{padding-block:22px}
  .actions{gap:8px;padding-block:16px}
  .actions button{padding-inline:10px;font-size:.875rem}
  .actions button[value=allow]{flex:1}
  [data-stage=review] .actions{flex-wrap:wrap}
  [data-stage=review] .actions button[value=allow]{flex-basis:100%}
  [data-stage=review] .actions button[value=edit]{margin-right:0}
  .account details>dl,.member{display:block}
  .member>div+div{margin-top:8px}
  .review-section{--inset:12px}
  body:is([data-stage=choices],[data-stage=review]){padding:6px;--gutter:14px}
  :is([data-stage=choices],[data-stage=review]) .brand{padding-block:9px}
  :is([data-stage=choices],[data-stage=review]) .section{padding-block:14px}
  :is([data-stage=choices],[data-stage=review]) .progress{margin-bottom:6px}
  :is([data-stage=choices],[data-stage=review]) .account{padding:10px 12px;margin-top:10px}
  :is([data-stage=choices],[data-stage=review]) .member>div+div{margin-top:4px}
  :is([data-stage=choices],[data-stage=review]) .content{margin-top:12px}
  [data-stage=choices] .actions{padding-block:10px}
  dl{display:block}
  dt:not(:first-child){margin-top:10px}
}
[data-stage=start] .actions{flex-wrap:wrap}
[data-stage=start] .actions button[value=cancel]{border-color:transparent;color:var(--muted);padding-inline:4px}
@media (max-width:360px){[data-stage=start] .actions{padding-inline:8px;gap:6px}}
[data-stage=start] .actions button.signin[value=allow]{
  flex:0 1 auto;max-width:100%;min-height:41px;padding:8px 11px 8px 10px;gap:11px;
  font:600 .9375rem/1.3 "Segoe UI",system-ui,sans-serif;border-radius:0;
  border:1px solid light-dark(#8c8c8c,#2f2f2f);color:light-dark(#5e5e5e,#fff);background:light-dark(#fff,#2f2f2f)}
.signin svg{forced-color-adjust:none}
.signin:hover:not(:focus-visible){outline:1px solid var(--muted);outline-offset:2px}
@media (max-height:440px){[data-stage=choices] .actions{position:static}}
@media (prefers-reduced-motion:reduce){*{scroll-behavior:auto!important;transition:none!important;animation:none!important}}
@media (forced-colors:active){
  main,.actions button,.appearance select,.option,details,.warning,.service-group,.coverage{border:1px solid CanvasText}
  :focus-visible{outline-color:Highlight}
  .actions button[value=allow],[data-stage=start] .actions button.signin[value=allow]{border:2px solid Highlight}
}`;

function icon(path: string, size = 18) {
  return `<svg aria-hidden="true" width="${size}" height="${size}" viewBox="0 0 24 24"
    fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
    <path d="${path}"/></svg>`;
}

function brand(name: string, text: Messages, subtitle?: string) {
  const mark = name === 'Sample Workspace'
    ? 'M3 12l9-3 9 3-3 6-6 2-6-2zM6 11V6h12v5M10 6V3h4v3M12 9v7M2 21l4-1m12 0 4 1'
    : 'M12 2 2 7l10 5 10-5zM2 12l10 5 10-5M2 17l10 5 10-5';
  return `<header class="brand"><div class="product">${icon(mark,32)}<span>${escape(name)}
      ${subtitle ? `<small>${escape(subtitle)}</small>` : ''}</span></div>
    <label class="appearance" hidden>${icon('M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0M12 3v18M15 7v10M18 10v4')}
      <select id="appearance" aria-label="${text.appearance}" title="${text.appearance}">
        <option value="system">${text.system}</option><option value="light">${text.light}</option><option value="dark">${text.dark}</option>
      </select></label></header>`;
}

const accountText = {
  en: { member: 'Signed in as', fallback: 'Signed-in member', organization: 'Organization',
    missing: 'Organization name unavailable', details: 'Account details', tenant: 'Tenant ID', id: 'Account ID' },
  es: { member: 'Sesión iniciada como', fallback: 'Miembro autenticado', organization: 'Organización',
    missing: 'Nombre de la organización no disponible', details: 'Detalles de la cuenta', tenant: 'ID de inquilino', id: 'ID de cuenta' },
  ja: { member: 'サインイン中のアカウント', fallback: 'サインイン済みのメンバー', organization: '組織',
    missing: '組織名を取得できません', details: 'アカウントの詳細', tenant: 'テナント ID', id: 'アカウント ID' },
};

export // Official Microsoft symbol and sign-in redlines. Keep the SVG unchanged and the label accessible.
// https://learn.microsoft.com/en-us/entra/identity-platform/howto-add-branding-in-apps
// https://learn.microsoft.com/en-us/entra/identity-platform/media/howto-add-branding-in-apps/ms-symbollockup_mssymbol_19.svg
const microsoftSymbol = `<svg xmlns="http://www.w3.org/2000/svg" width="21" height="21" viewBox="0 0 21 21"><title>MS-SymbolLockup</title><rect x="1" y="1" width="9" height="9" fill="#f25022"/><rect x="1" y="11" width="9" height="9" fill="#00a4ef"/><rect x="11" y="1" width="9" height="9" fill="#7fba00"/><rect x="11" y="11" width="9" height="9" fill="#ffb900"/></svg>`;

function signIn(language?: string | null) {
  const locale = localeFor(language);
  return `<button name="decision" value="allow" class="signin" lang="${locale}">
    <span aria-hidden="true">${microsoftSymbol}</span><span>${messages(language).signin}</span></button>`;
}

function account(identity: Identity, language?: string | null, clientName?: ClientName) {
  const locale = localeFor(language);
  const text = accountText[locale];
  const { email, oid, tid } = identity;
  const label = (value?: string) => value && !/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(value) ? value : '';
  const name = label(identity.name);
  const organization = label(identity.nickname);
  return `<div class="account" lang="${locale}">${icon('M20 21v-2a6 6 0 0 0-6-6h-4a6 6 0 0 0-6 6v2M16 6a4 4 0 1 1-8 0 4 4 0 1 1 8 0',24)}
    <div><div class="member"><div><small>${text.member}</small>
      <strong><bdi>${escape(name || email || text.fallback)}</bdi></strong>
      ${email && name && email !== name ? `<small><bdi>${escape(email)}</bdi></small>` : ''}</div>
      <div><small>${text.organization}</small><strong><bdi>${escape(organization || text.missing)}</bdi></strong></div>
    </div><details><summary>${text.details}</summary><dl>
      <dt>${text.tenant}</dt><dd><bdi>(${escape(tid)})</bdi></dd>
      ${email ? '' : `<dt>${text.id}</dt><dd><bdi>(${escape(oid)})</bdi></dd>`}
    </dl></details>
    ${email ? '' : `<small class="check">${messages(language, clientName).checkAccount}</small>`}</div></div>`;
}

type Screen = (
  | { stage: 'start' | 'choices' | 'review' | 'confirm' | 'outcome'; clientName: ClientName }
  | { stage: 'admin' | 'error'; clientName?: never }
) & {
  name: string;
  subtitle?: BrokerOptions['subtitle'];
  title: string;
  content: string;
  identity?: Identity;
  language?: string | null;
  approval?: boolean;
  form?: { csrf: string; label?: string; destructive?: boolean; consequence?: string; redirect?: string };
  assets?: BrokerOptions['choiceAssets'];
  status?: number;
};

function progress({ stage, approval, language, clientName }: Screen) {
  const text = messages(language);
  if (stage === 'admin') return text.admin;
  if (stage === 'error') return text.unavailable;
  requireValid(clientName === codex || clientName === checkName);
  if (stage === 'outcome') return escape(clientName);
  const step = stage === 'start' ? 1 : stage === 'review' ? 3 : 2;
  const total = approval ? 2 : 3;
  const bars = Array.from({ length: total }, (_, i) => i < step ? '<i class="active"></i>' : '<i></i>');
  const separator = { en: ' of ', es: ' de ', ja: '/' }[localeFor(language)];
  return `<span aria-hidden="true" class="steps">${bars.join('')}</span>${text.step} ${step}${separator}${total} · ${escape(clientName)}`;
}

export function screen(options: Screen) {
  const { name, title, stage, identity, form, content, status = 200 } = options;
  const assets = stage === 'choices' ? options.assets : undefined;
  requireValid(!assets || (!/<\/style/i.test(assets.css) && !/<\/script/i.test(assets.js)));
  const nonce = opaque();
  const described = form?.consequence ? ' aria-describedby="consequence"' : '';
  const allow = stage === 'start' ? signIn(options.language) : form?.label ?
    `<button name="decision" value="allow"${described}${form.destructive ? ' class="destructive"' : ''}>${escape(form.label)}
      ${stage === 'choices' ? icon('M4 12h16m-7-7 7 7-7 7') : ''}</button>` : '';
  const text = messages(options.language, options.clientName);
  const subtitle = typeof options.subtitle === 'function' ? options.subtitle(options.language ?? null) : options.subtitle;
  const html = `<!doctype html><html lang="${localeFor(options.language)}" data-theme="system"><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width,initial-scale=1">
    <title>${escape(title)} · ${escape(name)}</title><script nonce="${nonce}">${theme}</script>
    <style nonce="${nonce}">${css}\n${assets?.css ?? ''}</style></head>
    <body data-stage="${stage}"><main>${brand(name, text, subtitle)}
    ${form ? `<form method="post" action="/oauth/consent"><input type="hidden" name="csrf" value="${escape(form.csrf)}">` : ''}
    <div class="section"><div class="progress">${progress(options)}</div><h1>${escape(title)}</h1>
    ${identity ? account(identity, options.language, options.clientName) : ''}<div class="content">${content}
      ${form?.consequence ? `<aside class="warning" id="consequence"><strong>${escape(form.consequence)}</strong></aside>` : ''}
    </div></div>
    ${form ? `<footer class="actions">
      ${stage === 'review' ? `<button name="decision" value="edit" formnovalidate>${text.edit}</button>` : ''}
      <button name="decision" value="cancel" formnovalidate>${text.cancel}</button>
      ${allow}</footer></form>` : ''}</main>
    ${assets?.js ? `<script nonce="${nonce}">${assets.js}</script>` : ''}</body></html>`;
  const redirect = form?.redirect ? ' ' + new URL(form.redirect).origin : '';
  const destinations = form ? ' https://login.microsoftonline.com' + redirect : '';
  return new Response(html, { status, headers: {
    ...browserSecurity,
    'Content-Type': 'text/html; charset=utf-8',
    'Content-Security-Policy': browserSecurity['Content-Security-Policy'] + destinations +
      `; style-src 'nonce-${nonce}'; script-src 'nonce-${nonce}'`,
  } });
}
