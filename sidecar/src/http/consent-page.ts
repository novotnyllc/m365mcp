import type { ServerResponse } from "node:http";
import type { Preset } from "../config.ts";
import { random } from "../crypto/pkce.ts";
import { controls } from "./consent-controls.ts";
import { styles } from "./consent-styles.ts";

export type ConsentGroup = {
  id: string;
  label: string;
  section?: string;
  readScopes?: readonly string[];
  writeScopes?: readonly string[];
  writeIncludesRead?: boolean;
  readRequiresWrite?: readonly string[];
  read?: string;
  write?: string;
  requiresAll?: boolean;
};

const escapes: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const escape = (value: string) => value.replace(/[&<>"']/g, (c) => escapes[c]!);

const icons = {
  expand: "m9 5 7 7-7 7",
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

function scopeDetails({ label, read, readScopes, writeScopes, writeIncludesRead }: ConsentGroup) {
  if (!readScopes && !writeScopes) return "";
  function list(label: string, scopes?: readonly string[]) {
    if (!scopes) return "";
    const names = scopes.map(scope => `<code>${escape(scope)}</code>`).join(", ");
    return `<p><strong>${label}</strong> · ${names || "No additional scopes"}</p>`;
  }
  return `<details class="scopes"><summary aria-label="API scopes for ${escape(label)}">API scopes</summary>
    ${list("Read uses", readScopes)}${list(read || writeIncludesRead ? "Read &amp; write uses" : "Allow uses", writeScopes)}</details>`;
}

function area(group: ConsentGroup, i: number) {
  const { id, label, read, write, requiresAll } = group;
  const binary = write && !read && !group.writeIncludesRead;
  function option(value: string, text: string) {
    return `<label><input type="radio" name="access.${escape(id)}" value="${value}"${value === "none" ? " checked" : ""}>
      <span>${text}</span></label>`;
  }
  const requirements = requiresAll ? [
    read && "Reading requires read access in every area that supports it.",
    write && "Writing requires full access to every other area.",
  ].filter(Boolean).join(" ") : "";
  return `<div class="area" role="radiogroup" aria-labelledby="area-${i}" aria-describedby="info-${i}"${requiresAll ? " data-advanced" : ""}${binary ? " data-action" : ""}>
    <div>
      <h3 id="area-${i}">${escape(label)}</h3>
      <div id="info-${i}">
        ${read ? `<p>${escape(read)}</p>` : ""}
        ${write ? `<p>${read ? "<strong>Write</strong> · " : ""}<span class="effect">${escape(write)}</span></p>` : ""}
        ${requirements ? `<p>${requirements}</p>` : ""}
        ${read && group.readRequiresWrite?.length ? `<p class="scope-alert">Read-only tools here require write-capable scopes · <span>${escape(group.readRequiresWrite.join(", "))}</span></p>` : ""}
      </div>
      ${scopeDetails(group)}
    </div>
    <div class="choices">
      ${option("none", "None")}
      ${read ? option("read", "Read") : ""}
      ${write ? option("write", binary ? "Allow" : "Read &amp; write") : ""}
    </div>
  </div>`;
}

function shortcuts(groups: readonly ConsentGroup[], section?: string) {
  if (groups.length < 2) return "";
  const ordinary = groups.filter(g => !g.requiresAll);
  const broad = groups.find(g => g.requiresAll);
  const label = section ? "Set access for " + escape(section) : "Set all permissions shown";
  const actions = ordinary.filter(g => g.write && !g.read && !g.writeIncludesRead).map(g => "“" + escape(g.label) + "”");
  const action = (level: "none" | "read" | "write", text: string) =>
    `<button type="button" data-set="${level}">${section ? "" : icon(level === "none" ? "off" : level)}${text}</button>`;
  return `<div class="${section ? "local" : "quick"}" role="group" aria-label="${label}" hidden>
    ${section ? "<span>Apply to this section</span>" : ""}
    ${action("none", "All off")}
    ${ordinary.some(g => g.read) ? action("read", "Read only") : ""}
    ${ordinary.some(g => g.write) ? action("write", "Read &amp; write") : ""}
    ${actions.length ? `<p>Read &amp; write includes ${new Intl.ListFormat("en").format(actions)}.</p>` : ""}
    ${broad ? `<p>These shortcuts leave “${escape(broad.section ?? broad.label)}” off.
      ${broad.write ? `<strong>Separate write permission</strong> · ${escape(broad.write)}` : ""}</p>` : ""}
  </div>`;
}

function permissions(groups: readonly ConsentGroup[], retry?: boolean) {
  // A cross-service option must never be enabled by a single section's shortcut.
  const sections = Map.groupBy(groups, group => group.requiresAll ? group : group.section);
  let index = 0;
  const content = Array.from(sections.values(), members => {
    const rows = members.map(group => area(group, index++)).join("");
    const name = members[0]!.section;
    if (!name) return rows;
    const preview = members.map(group => escape(group.label)).join(" · ");
    return `<details class="section"${retry || sections.size === 1 ? " open" : ""}>
      <summary>${icon("expand")}<strong>${escape(name)}</strong>
        <span class="tally"></span><span class="preview">${preview}</span>
      </summary>
      ${members.length > 1 ? shortcuts(members, name) : ""}
      ${rows}
    </details>`;
  }).join("");
  return `<h2>Choose permissions</h2>
    <p>Choose only the permissions this client needs.</p>
    ${shortcuts(groups)}
    <noscript><p>Select at least one area before allowing access.</p></noscript>
    ${content}`;
}

function levels(presets: Preset[]) {
  return `<h2>Choose an access level</h2>
    <p>Choose only what this client needs.</p>
    <fieldset><legend>Access level</legend>
      ${presets.map(p => `<label><input type="radio" name="preset" value="${escape(p.name)}" required> <bdi>${escape(p.name)}</bdi></label>`).join("")}
    </fieldset>`;
}

function duration(seconds: number) {
  const unit = seconds % 86400 === 0 ? "day" : seconds % 3600 === 0 ? "hour" : seconds % 60 === 0 ? "minute" : "second";
  const count = seconds / { day: 86400, hour: 3600, minute: 60, second: 1 }[unit];
  return count + " " + unit + (count === 1 ? "" : "s");
}

export function consentPage(
  res: ServerResponse,
  data: {
    client_id: string;
    label: string;
    redirect_uri: string;
    csrf: string;
    tid?: string;
    selectionError?: boolean;
    cloudflare?: boolean;
    m365?: boolean;
    absoluteGrantTtlS?: number;
  },
  presets: Preset[],
  groups?: readonly ConsentGroup[],
) {
  const client = URL.parse(data.client_id);
  const redirect = new URL(data.redirect_uri);
  const loopback = ["127.0.0.1", "[::1]", "localhost"].includes(redirect.hostname);
  const destination = loopback || redirect.origin === "null" ? data.redirect_uri : redirect.origin;
  const limits = `<p class="limits">The proxy limits tools.${groups ? " Even read-only tools can require write permissions." : ""} Microsoft tokens may carry broader access already granted.</p>`;
  const broad = groups?.find(group => group.requiresAll);
  const renewal = data.absoluteGrantTtlS
    ? `This client can renew access for up to ${duration(data.absoluteGrantTtlS)}.`
    : "Access can continue indefinitely. Each renewal restarts the 90-day expiry period.";
  const error = data.selectionError ? `<div role="alert" tabindex="-1" autofocus>
    <strong>Check your selection</strong>
    <p>${groups ? "Choose at least one permission and check the requirements for any access across services." : "Select an access level before approving."} Your choices have been reset.</p>
  </div>` : "";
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
        <p>Approve only connections you started yourself.${loopback ? "" : " An app can claim a public client ID without proving its identity."}</p>
        <dl>
          <dt>${icon("account")}Signed in as</dt><dd><bdi>${escape(data.label)}</bdi></dd>
          <dt>${icon("client")}MCP client ID</dt>
          <dd>${client ? clientID : `<strong>Unverified registration</strong><details><summary>Show client ID</summary>${clientID}</details>`}</dd>
          <dt>${icon("destination")}Return destination</dt><dd><code dir="ltr">${escape(destination)}</code></dd>
        </dl>
        ${warning}
        ${groups ? limits : ""}
        ${data.m365 ? `<details class="processing"><summary>How Azure processes your data</summary>
          <p>The client can read selected data directly. For analysis, Azure runs the entire program the client submits in a temporary sandbox. The program may contain private text or earlier results. Keep secrets out of it.</p>
          <p>The broker passes up to four lists named input1 through input4. Each contains UTC dates and read status for mail or cancellation status for events. The client receives daily counts of unread mail and meetings. Direct reads can return full records.</p>
          <p>Batches, attachments and download links are unavailable.</p>
        </details>` : ""}
      </section>
      <form method="post" autocomplete="off">
        <input type="hidden" name="csrf" value="${escape(data.csrf)}">
        ${error}
        ${data.m365 ? `<aside class="processing-note"><div>
          ${groups?.some(g => g.id === "mail" || g.id === "calendars") ? "<p>With personal mail or calendar access, Azure can run all code the client submits, including any earlier results it embeds. Only the records added by the broker are limited to dates and status flags.</p>" : ""}
          ${data.cloudflare ? "<p>Cloudflare also processes traffic to this service.</p>" : ""}
          <p>The client can make the changes you select here, including sending email if enabled, without asking again.</p>
        </div></aside>` : ""}
        ${groups ? permissions(groups, data.selectionError) : levels(presets) + limits}
        <footer>
          <div class="impact">
            ${groups ? `<div role="status"><p id="summary"></p>
              <p id="read-warning" hidden></p>
              <p id="full" hidden>${icon("warning")}${escape(broad?.write ?? "")}</p>
            </div>` : ""}
            <details id="review">
              <summary>Review connection details</summary>
              <div class="review-body" role="region" aria-label="Connection review">
                <p><strong>Signed in as</strong> <bdi>${escape(data.label)}</bdi></p>
                ${data.tid ? `<p><strong>Tenant ID</strong> <code>${escape(data.tid)}</code></p>` : ""}
                <p><strong>MCP client ID</strong> ${client ? clientID : `Unverified registration · ${clientID}`}</p>
                <p><strong>Return destination</strong> <code dir="ltr">${escape(redirect.host || destination)}</code></p>
                ${warning}
                <p>${renewal} A server operator can disconnect this client.</p>
                ${groups ? '<div id="selected"></div>' : ""}
              </div>
            </details>
          </div>
          <div class="actions">
            <button name="decision" value="cancel" formnovalidate>Cancel</button>
            <button name="decision" value="approve">${groups ? "Allow selected access" : "Allow access"}</button>
          </div>
        </footer>
      </form>
    </div>`,
    !!groups,
    data.selectionError ? 400 : 200,
  );
}
