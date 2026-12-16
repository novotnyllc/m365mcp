import type { ServerResponse } from "node:http";
import { random } from "../crypto/pkce.ts";
import type { Direct } from "../dispatch.ts";
import type { Outcome } from "../store/actions.ts";
import type { Metadata } from "../store/types.ts";

const entities: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const escape = (value: string) => value.replace(/[&<>"']/g, c => entities[c]!);
const styles = `
:root {
  color-scheme: light dark;
  --ground: #edf2f7; --surface: white; --ink: #132844; --muted: #50637a; --line: #cfdae7;
  --well: #f1f5fa; --accent: #1956b9; --on-accent: white; --warning: #824008; --notice: #fff5dd;
}
@media (prefers-color-scheme: dark) {
  :root {
    --ground: #0d1521; --surface: #182231; --ink: #eff5ff; --muted: #b7c7dc; --line: #435369;
    --well: #101b2a; --accent: #99c3ff; --on-accent: #0b2549; --warning: #ffda9a; --notice: #362b1f;
  }
}
* { box-sizing: border-box }
body { margin: 0; color: var(--ink); background: var(--ground); font: 1rem/1.5 system-ui, sans-serif }
main { margin: clamp(1rem, 3vh, 3rem) auto; padding: 0 1rem; max-width: 45rem; overflow-wrap: anywhere }
header { display: flex; gap: .6rem; align-items: center; font-size: .95rem; font-weight: 600; margin-bottom: 1rem }
svg { width: 1.4rem; height: 1.4rem; color: var(--accent) }
article { border: 1px solid var(--line); background: var(--surface); border-radius: 1.25rem;
  padding: clamp(1.125rem, 5vw, 2.25rem); box-shadow: 0 .5rem 2rem #13284408 }
h1 { margin: 0; line-height: 1.16; font-size: clamp(1.65rem, 4vw, 2.1rem); letter-spacing: -.025em }
p { margin: .8rem 0 0; color: var(--muted) }
strong, bdi { color: var(--ink) }
dl { margin: 1rem 0 0 }
.account { margin-top: 1rem; border-block: 1px solid var(--line); padding: .75rem 0 }
.account dl:first-child { margin: 0 }
.account dt { margin-top: 0 }
.account dd { margin-bottom: .3rem }
.ids { display: grid; grid-template-columns: max-content minmax(0, 1fr); gap: .15rem .8rem; margin-top: .55rem }
.ids dt, .ids dd { font-size: .825rem; margin: 0; font-weight: 400; color: var(--muted) }
.ids dd { font-variant-numeric: tabular-nums }
dt { color: var(--muted); font-size: .9rem; font-weight: 600; margin: .85rem 0 .2rem }
dd { margin: 0; font-weight: 550; white-space: pre-wrap }
.body { background: var(--well); padding: 1rem; border-radius: .6rem; font-weight: 400;
  white-space: break-spaces; unicode-bidi: plaintext; line-height: 1.55 }
.warning { color: var(--warning); background: var(--notice); border-radius: .6rem; padding: .9rem 1rem; margin-top: 1.25rem }
small { display: block; font-size: .85rem; color: var(--muted); margin-top: .5rem }
label { display: block; margin-top: 1.2rem }
input { width: 1.2rem; height: 1.2rem; vertical-align: middle; accent-color: var(--accent) }
footer { display: flex; gap: .75rem; flex-wrap: wrap; justify-content: flex-end; margin-top: 1.5rem }
button { font: inherit; font-weight: 600; color: inherit; background: var(--surface);
  cursor: pointer; min-height: 2.85rem; padding: .55rem 1.3rem; border: 1px solid var(--line); border-radius: .6rem }
.primary { color: var(--on-accent); background: var(--accent); border-color: var(--accent) }
button:hover { filter: brightness(.94) }
:focus-visible { outline: .2rem solid var(--accent); outline-offset: .2rem }
@media (max-width: 30rem) {
  .ids { display: block }
  .ids dt { margin-top: .3rem; font-weight: 600 }
  main { padding: 0 .65rem; margin: 1rem auto }
  footer { gap: .6rem }
  button { flex: 1 1 auto; padding-inline: .75rem }
}`;

function page(res: ServerResponse, title: string, body: string, status = 200) {
  const nonce = random(18);
  // Keep the Origin on form submissions without sending the action or callback path.
  res.writeHead(status, {
    "Content-Type": "text/html; charset=utf-8",
    "Referrer-Policy": "strict-origin",
    "Content-Security-Policy": `default-src 'none'; style-src 'nonce-${nonce}'; frame-ancestors 'none'; base-uri 'none'; form-action 'self' https://login.microsoftonline.com`,
    "X-Frame-Options": "DENY",
    "Cross-Origin-Opener-Policy": "same-origin",
  });
  res.end(`<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${title} · Microsoft 365</title><style nonce="${nonce}">${styles}</style>
<main><header><svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round" stroke-width="1.9">
<path d="M12 2 3 6v5q0 7 9 11 9-4 9-11V6Z M8 12l3 3 5-6"/></svg>Microsoft 365 · Action review</header>
<article><h1>${title}</h1>${body}</article></main></html>`);
}

export function startPage(res: ServerResponse, csrf: string) {
  page(res, "Review a request", `<p>Sign in with the Microsoft account you connected to the app. You’ll see the exact request before you decide.</p>
    <p>Signing in won’t send or change anything. If Microsoft asks for new permissions, cancel.</p>
    <form method="post" action="/actions/start"><input type="hidden" name="csrf" value="${csrf}">
    <footer><button class="primary">Sign in to review</button></footer></form>`);
}

export function reviewPage(
  res: ServerResponse, grant: Metadata, label: string, input: Direct, expires: number, csrf: string, reconcile: boolean,
) {
  const mail = input.operation === "send-mail";
  const calendar = input.operation === "create-calendar";
  const args = input.arguments;
  const action = mail ? "Send email" : calendar ? "Create calendar" : "Create task list";
  const title = reconcile ? "Review a matching request" : mail ? "Send this email?" : calendar ? "Create this calendar?" : "Create this To Do list?";
  const login = !label?.trim() || label.toLowerCase() === grant.oid || /[\p{Cc}\p{Cf}]/u.test(label)
    ? "Sign-in name unavailable"
    : `Sign-in name · <bdi>${escape(label)}</bdi>`;
  const client = grant.client_id.startsWith("https:") ? escape(grant.client_id) : "Dynamically registered app";
  const field = (key: string) => escape(String(args[key]));
  const effect = mail
    ? `<dt>To</dt><dd dir="ltr">${field("to")}</dd>
       <dt>Subject</dt><dd dir="auto">${field("subject")}</dd>
       <dt>Message · plain text</dt><dd class="body">${field("text")}</dd>`
    : `<dt>${calendar ? "Calendar" : "To Do list"} name</dt><dd dir="auto">${field(calendar ? "name" : "displayName")}</dd>`;
  const disclosure = mail
    ? "This recipient may be outside your organization. Check the full address and message. There are no attachments. Once sent, the app can’t take this email back."
    : "This creates one empty " + (calendar ? "calendar" : "task list") + " in the account shown above.";
  const caution = reconcile
    ? "These details match an earlier request that Microsoft may have accepted. Check the account directly. A delayed result could still cause a duplicate. If you’re unsure, cancel."
    : disclosure;
  page(res, title, `<p>Requested by <bdi>${client}</bdi></p>
    <small>A public client ID can’t prove which app made this request.</small>
    <section class="account">
      <dl><dt>${mail ? "Sending account" : "Signed-in account"}</dt><dd>${login}</dd></dl>
      <dl class="ids"><dt>Tenant</dt><dd>${escape(grant.tid)}</dd><dt>Account ID</dt><dd>${escape(grant.oid)}</dd></dl>
      ${mail ? "<small>Microsoft sends from this account’s mailbox. The outgoing email address is unverified and may differ from the sign-in name. Cancel if you’re unsure.</small>" : ""}
    </section>
    <dl>${effect}</dl>
    <p class="warning">${caution}</p>
    <form method="post" action="/actions/decision"><input type="hidden" name="csrf" value="${csrf}">
    ${reconcile ? `<p>Clearing the block won’t repeat the action. A new request and a separate approval will be required.</p>
      <label><input type="checkbox" name="checked" value="yes" required> I verified this action did not complete and understand the risk of a duplicate.</label>` : ""}
    <small>Review expires ${new Date(expires * 1000).toUTCString()}.</small>
    <footer><button name="decision" value="decline" formnovalidate>Cancel</button>
    <button class="primary" name="decision" value="${reconcile ? "reconcile" : "approve"}">${reconcile ? "Clear block" : action}</button></footer></form>`);
}

const messages = {
  declined: ["Request declined", "This request won’t run. You can close this window."],
  expired: ["Review link expired", "You can no longer approve this request. Check its status in the requesting app."],
  completed: ["Request accepted", "Microsoft accepted the request. You can close this window."],
  failed: ["Request blocked", "This request could not complete. Check Microsoft 365 before starting another request."],
  unknown: ["Outcome unknown", "Microsoft may have accepted this request. Do not repeat it. Check the account directly in Microsoft 365."],
  duplicate: ["Matching request blocked", "A matching request may already have run. Do not repeat it."],
  blocked: ["Block kept", "The earlier action may have completed. Check Microsoft 365 and don’t repeat it."],
  reconciled: ["Block cleared", "No action was repeated. Any new request will need its own review and approval."],
  invalid: ["Review unavailable", "This request could not be verified. Check its status in the requesting app before taking any further action."],
};
export function outcomePage(
  res: ServerResponse, status: Exclude<Outcome, "pending"> | "reconciled" | "blocked" | "duplicate" | "invalid", code = 200,
) {
  const [title, text] = messages[status];
  page(res, title!, `<p>${text}</p>`, code);
}
