import type { ServerResponse } from "node:http";
import type { Preset } from "../config.ts";
import { random } from "../crypto/pkce.ts";
import { controls } from "./consent-controls.ts";
import { styles } from "./consent-styles.ts";

export type ConsentGroup = {
  id: string;
  label: string;
  read?: string;
  write?: string;
  requiresAll?: boolean;
};

const escapes: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const escape = (value: string) => value.replace(/[&<>"']/g, (c) => escapes[c]!);

const icons = {
  account: "M20 21v-1a6 6 0 0 0-6-6h-4a6 6 0 0 0-6 6v1 M16 7a4 4 0 1 1-8 0 4 4 0 1 1 8 0Z",
  client: "M4 3h16a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2ZM12 17v4m-4 0h8",
  destination: "M3 19v-4a7 7 0 0 1 7-7h11m-6-6 6 6-6 6",
  warning: "M10.3 4a2 2 0 0 1 3.4 0l8 14a2 2 0 0 1-1.7 3H4a2 2 0 0 1-1.7-3ZM12 10v4m0 3v.2",
  off: "M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0ZM6 6l12 12",
  read: "M2 12Q12-3 22 12 12 27 2 12ZM15 12a3 3 0 1 1-6 0 3 3 0 1 1 6 0Z",
  write: "M4 15 16 3a2 2 0 0 1 3 0l2 2a2 2 0 0 1 0 3L9 20l-6 1ZM14 5l5 5",
};

function icon(name: keyof typeof icons) {
  return `<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"
    stroke-linecap="round" stroke-linejoin="round"><path d="${icons[name]}"/></svg>`;
}

export function page(res: ServerResponse, content: string, grouped = false, status = 200) {
  const nonce = random(18);
  const script = grouped ? `script-src 'nonce-${nonce}';` : "";
  res.writeHead(status, {
    "Content-Type": "text/html; charset=utf-8",
    "Content-Security-Policy":
      `default-src 'none'; style-src 'nonce-${nonce}'; ${script} frame-ancestors 'none'; base-uri 'none'`,
    "X-Frame-Options": "DENY",
  });
  res.end(`<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Account access</title><style nonce="${nonce}">${styles}</style>
<main>${content}</main>${grouped ? `<script nonce="${nonce}">${controls}</script>` : ""}</html>`);
}

function area(group: ConsentGroup, i: number) {
  const { id, label, read, write, requiresAll } = group;
  function option(value: string, text: string) {
    return `<label><input type="radio" name="access.${escape(id)}" value="${value}"${value === "none" ? " checked" : ""}>
      <span>${text}</span></label>`;
  }
  const requirements = requiresAll ? [
    read && "Reading requires read access in every area that supports it.",
    write && "Writing requires full access to every other area.",
  ].filter(Boolean).join(" ") : "";
  return `<div class="area" role="radiogroup" aria-labelledby="area-${i}" aria-describedby="info-${i}"${requiresAll ? " data-advanced" : ""}>
    <div>
      <h3 id="area-${i}">${escape(label)}</h3>
      <div id="info-${i}">
        ${read ? `<p>${escape(read)}</p>` : ""}
        ${write ? `<p>${read ? "<strong>Write</strong> · " : ""}${escape(write)}</p>` : ""}
        ${requirements ? `<p>${requirements}</p>` : ""}
      </div>
    </div>
    <div class="choices">
      ${option("none", "None")}
      ${read ? option("read", "Read") : ""}
      ${write ? option("write", read ? "Read &amp; write" : "Allow") : ""}
    </div>
  </div>`;
}

function permissions(groups: readonly ConsentGroup[]) {
  return `<h2>Choose permissions</h2>
    <p>Give this client only the access it needs.</p>
    <div class="quick" role="group" aria-label="Set all permissions" hidden>
      <button type="button" data-set="none">${icon("off")}All off</button>
      ${groups.some(g => g.read) ? `<button type="button" data-set="read">${icon("read")}Read only</button>` : ""}
      ${groups.some(g => g.write) ? `<button type="button" data-set="write">${icon("write")}Full access</button>` : ""}
    </div>
    <noscript><p>Select at least one area before allowing access.</p></noscript>
    ${groups.map(area).join("")}`;
}

function levels(presets: Preset[]) {
  return `<h2>Choose an access level</h2>
    <p>Choose only what this client needs.</p>
    <fieldset><legend>Access level</legend>
      ${presets.map((p, i) => `<label><input type="radio" name="preset" value="${escape(p.name)}"${i === 0 ? " checked" : ""}> <bdi>${escape(p.name)}</bdi></label>`).join("")}
    </fieldset>`;
}

export function consentPage(
  res: ServerResponse,
  data: { client_id: string; label: string; redirect_uri: string; csrf: string },
  presets: Preset[],
  groups?: readonly ConsentGroup[],
) {
  const client = URL.parse(data.client_id);
  const redirect = new URL(data.redirect_uri);
  const loopback = ["127.0.0.1", "[::1]", "localhost"].includes(redirect.hostname);
  const destination = loopback || redirect.origin === "null" ? data.redirect_uri : redirect.origin;
  const limits = `<p class="limits">The proxy and MCP server limit tool access. Microsoft Entra tokens may include broader permissions already granted.</p>`;
  const broad = groups?.find(group => group.requiresAll);
  const clientID = `<code dir="ltr">${escape(data.client_id)}</code>`;
  const different = client?.origin !== redirect.origin;
  const warning = different || loopback
    ? `<aside>${icon("warning")}<div>${different ? "<strong>The client and return destination have different origins.</strong>" : ""}
      ${loopback ? "A public client ID cannot prove which app is listening on this port. Never share the loopback URL." : "Check both addresses before continuing."}</div></aside>`
    : "";
  // no-referrer makes browsers send Origin: null on form POST. Keep the transaction path private.
  res.setHeader("Referrer-Policy", "strict-origin");
  page(
    res,
    `<div class="request">
      <section class="identity">
        <h1>Review connection</h1>
        <p>Approve only connections you started yourself.</p>
        <dl>
          <dt>${icon("account")}Signed in as</dt><dd><bdi>${escape(data.label)}</bdi></dd>
          <dt>${icon("client")}MCP client ID</dt>
          <dd>${client ? clientID : `<strong>Unverified registration</strong><details><summary>Show client ID</summary>${clientID}</details>`}</dd>
          <dt>${icon("destination")}Return destination</dt><dd><code dir="ltr">${escape(destination)}</code></dd>
        </dl>
        ${warning}
        ${groups ? limits : ""}
      </section>
      <form method="post" autocomplete="off">
        <input type="hidden" name="csrf" value="${escape(data.csrf)}">
        ${groups ? permissions(groups) : levels(presets) + limits}
        <footer>
          ${groups ? `<div class="impact" role="status"><p id="summary"></p>
            <p id="full" hidden>${icon("warning")}${escape(broad?.write ?? "")}</p></div>` : ""}
          <div class="actions">
            <button name="decision" value="cancel">Cancel</button>
            <button name="decision" value="approve">${groups ? "Allow selected access" : "Allow access"}</button>
          </div>
        </footer>
      </form>
    </div>`,
    !!groups,
  );
}
