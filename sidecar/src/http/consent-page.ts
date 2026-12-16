import type { ServerResponse } from "node:http";
import type { Preset } from "../config.ts";

const escapes: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const escape = (value: string) => value.replace(/[&<>"']/g, (c) => escapes[c]!);
export function page(res: ServerResponse, content: string) {
  res.writeHead(200, {
    "Content-Type": "text/html; charset=utf-8",
    "Content-Security-Policy":
      "default-src 'none'; style-src 'unsafe-inline'; frame-ancestors 'none'; base-uri 'none'",
    "X-Frame-Options": "DENY",
  });
  res.end(`<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Account access</title><style>
body{margin:auto;max-width:38rem;padding:clamp(1rem,4vw,3rem);color:#16263a;background:#fafbfc;font:1rem/1.5 system-ui;overflow-wrap:anywhere}
h1{font-size:1.65rem;line-height:1.2}dt,legend{font-weight:650}dd{margin:0 0 .75rem}bdi,code{unicode-bidi:isolate}
aside{background:#fff3da;border-left:4px solid #bd6100;padding:.8rem 1rem}fieldset{border:1px solid #9ca6af;border-radius:.5rem}
label{display:block;padding:.65rem 0}button{border:1px solid #174c78;border-radius:.4rem;color:#174c78;padding:.65rem 1rem;font:inherit;cursor:pointer}
button[value=approve]{background:#174c78;color:white}
</style><main>${content}</main></html>`);
}
export function consentPage(
  res: ServerResponse,
  data: { client_id: string; label: string; redirect_uri: string; csrf: string },
  presets: Preset[],
) {
  const client = URL.parse(data.client_id);
  const redirect = new URL(data.redirect_uri);
  const loopback = ["127.0.0.1", "[::1]", "localhost"].includes(redirect.hostname);
  const destination = loopback || redirect.origin === "null" ? data.redirect_uri : redirect.origin;
  const warning =
    client?.origin === redirect.origin
      ? ""
      : "<strong>The client and return destination have different origins.</strong> ";
  // no-referrer makes browsers send Origin: null on form POST. Keep the transaction path private.
  res.setHeader("Referrer-Policy", "strict-origin");
  page(
    res,
    `<h1>Allow this client to use your account?</h1>
<dl><dt>Signed in as</dt><dd><bdi>${escape(data.label)}</bdi></dd>
<dt>Client</dt><dd>${client ? "" : "<strong>Unverified registration</strong><br>"}<code>${escape(data.client_id)}</code></dd>
<dt>Return destination</dt><dd><code>${escape(destination)}</code></dd></dl>
<aside>${warning}Approve only connections you started yourself.${loopback ? " A public client ID cannot prove which app is listening on this port. Never share the loopback URL." : ""}</aside>
<form method="post"><input type="hidden" name="csrf" value="${escape(data.csrf)}">
<p>Choose what this client can do. Microsoft Entra may include all permissions previously granted for this resource in its token. The proxy and selected server enforce your choice.</p>
<fieldset><legend>Access level</legend>${presets.map((p, i) => `<label><input type="radio" name="preset" value="${escape(p.name)}"${i === 0 ? " checked" : ""}> ${escape(p.name)}</label>`).join("")}</fieldset>
<p><button name="decision" value="cancel">Cancel</button> <button name="decision" value="approve">Allow access</button></p></form>`,
  );
}
