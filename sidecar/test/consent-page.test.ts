import { listenerDigest } from "../src/catalog.ts";
import { readFileSync } from "node:fs";
import http from "node:http";
import { expect, test } from "vitest";
import { consentPage, type ConsentGroup } from "../src/http/consent-page.ts";
import { listen, setup } from "./web.ts";

const groups: ConsentGroup[] = [
  { id: "mail", label: "Mail", read: "Read messages.", write: "Delete messages." },
  { id: "send", label: "Send mail", write: "Send on your behalf." },
  { id: "people", label: "People", read: "View <contacts> & coworkers." },
  { id: "advanced", label: "Advanced", read: "Search across areas.", write: "Batch actions.", requiresAll: true },
];

async function render(policy?: ConsentGroup[], selectionError = false) {
  const data = {
    client_id: "https://example.org/client",
    redirect_uri: "https://example.org/callback",
    csrf: "synthetic",
    tid: "tenant&test",
    absoluteGrantTtlS: 3600,
    selectionError,
    label: '"></style><script>alert(1)</script>',
  };
  const origin = await listen(
    http.createServer((_req, res) => consentPage(res, data, [{ name: "Lookup", origin: "https://example.org" }], policy)),
  );
  const response = await fetch(origin);
  return { status: response.status, html: await response.text(), csp: response.headers.get("content-security-policy")! };
}

test("grouped consent posts one native choice per area, starts off and omits unsupported levels", async () => {
  const { html } = await render(groups);
  expect(html).not.toContain('name="preset"');
  expect(html.match(/name="access\.[^"]+" value="none" checked/g)).toHaveLength(4);
  for (const group of groups) {
    for (const level of ["none", "read", "write"] as const) {
      const supported = level === "none" || !!group[level];
      expect(html.includes(`name="access.${group.id}" value="${level}"`)).toBe(supported);
    }
  }
  expect(html).toContain("View &lt;contacts&gt; &amp; coworkers.");
  expect(html).toContain("Send on your behalf.");
  expect(html).toContain("Batch actions.");
  expect(html).toContain('name="decision" value="cancel"');
  expect(html).toContain('name="decision" value="approve"');
});

test("only the grouped form includes script and only with a fresh CSP nonce", async () => {
  const first = await render(groups);
  const second = await render(groups);
  const generic = await render();
  for (const { csp, html } of [first, second, generic]) {
    expect(csp).not.toContain("unsafe-inline");
    expect(csp).toContain("default-src 'none'");
    expect(csp).toContain("frame-ancestors 'none'");
    expect(html).not.toContain("<script>alert(1)");
  }
  const nonce = /script-src 'nonce-([^']+)'/.exec(first.csp)![1]!;
  expect(first.html).toContain(`<script nonce="${nonce}">`);
  expect(second.csp).not.toContain(nonce);
  expect(generic.html).not.toContain("<script");
  expect(generic.html).toContain('name="preset" value="Lookup" required');
  expect(generic.html).not.toContain("Microsoft 365");
});

test("even matching client and return origins show the public client warning before the form", async () => {
  for (const policy of [groups, undefined]) {
    const { html } = await render(policy);
    expect(html.slice(0, html.indexOf("<form"))).toContain("claim a public client ID without proving its identity");
  }
});

test("a single visible area needs no duplicate bulk shortcuts", async () => {
  const delivery = await render([{ id: "send", label: "Dispatch", write: "Send the order." }]);
  expect(delivery.html).not.toContain('data-set="read"');
  expect(delivery.html).not.toContain('data-set="write"');
  expect(delivery.html).not.toContain("Microsoft 365");
  expect(delivery.html).not.toContain("send mail");
  const lookup = await render([{ id: "items", label: "Inventory", read: "List stock." }]);
  expect(lookup.html).not.toContain('data-set="write"');
  expect(lookup.html).not.toContain('data-set="read"');
});

test("sections disclose the supplied API scopes and keep independent choices in the form", async () => {
  const { html } = await render([
    { ...groups[0]!, section: "Work <mail>", readScopes: ["Mail.Read"], writeScopes: ["Mail.ReadWrite"] },
    { ...groups[1]!, section: "Work <mail>", writeScopes: ["Mail.Send"] },
    { ...groups[2]!, section: "Directory", readScopes: ["lookup&people"] },
    { ...groups[3]!, section: "Advanced", readScopes: [], writeScopes: [] },
  ]);
  expect(html).toContain("<details");
  expect(html).toContain("Work &lt;mail&gt;");
  expect(html).not.toContain("Work <mail>");
  expect(html).toContain("Mail.ReadWrite");
  expect(html).toContain("Mail.Send");
  expect(html).toContain("lookup&amp;people");
  expect(html).toContain("Read &amp; write uses");
  expect(html).toContain("These shortcuts leave");
  expect(html).toContain("read-only tools");
  expect(html).toContain("No additional scopes");
  expect(html.match(/name="access\.[^"]+" value="none" checked/g)).toHaveLength(4);
});

test("each shortcut lists only the standalone actions it enables and escapes their labels", async () => {
  const { html } = await render([
    { ...groups[0]!, section: "Mail" },
    { ...groups[1]!, section: "Mail" },
    { id: "post", label: "Post <message>", section: "Chat", write: "Post in a channel." },
    { id: "edit", label: "Edit chats", section: "Chat", write: "Read and edit.", writeIncludesRead: true },
  ]);
  const disclosures = Array.from(html.matchAll(/<p>Read &amp; write includes (.*?)\.<\/p>/g), m => m[1]);
  expect(disclosures).toEqual([
    "“Send mail” and “Post &lt;message&gt;”",
    "“Send mail”",
    "“Post &lt;message&gt;”",
  ]);
});

test("Microsoft consent discloses access across accounts and SharePoint tools", async () => {
  const config = (file: string) => readFileSync(new URL("../../infra/" + file, import.meta.url), "utf8");
  const scopes = JSON.parse(config("m365-scopes.lock.json")).join(" ");
  const { begin } = await setup({
    ALLOWED_SCOPES: scopes, ENTRA_SCOPES: scopes, PERMISSION_GROUPS: config("m365-permissions.json"),
    M365_LISTENER_DIGEST: listenerDigest,
  }, true);
  const { page } = await begin();
  expect(page.status).toBe(200);
  const rows = page.body.split('<div class="area"').slice(1);
  function area(id: string) {
    return rows.find(row => row.includes(`name="access.${id}"`));
  }
  expect(area("shared-mail")).toContain("your own mailbox and any other mailbox you can access");
  expect(area("shared-send")).toContain("your own mailbox or any other mailbox you can send from");
  expect(area("shared-calendars")).toContain("your own calendars and any other calendars you can access");
  expect(area("files")).toContain("OneDrive and SharePoint document libraries");
  expect(area("sharing")).toContain("OneDrive and SharePoint libraries");
  expect(area("lists")).toContain("change or delete SharePoint document library items");
  expect(area("advanced")).toContain("Subscriptions can keep sending updates to other services after this client disconnects");
});

test("a combined tier still discloses reads when the narrower choice is unavailable", async () => {
  const { html } = await render([{
    id: "mail", label: "Mail", write: "Read and edit.", writeIncludesRead: true, writeScopes: ["Mail.ReadWrite"],
  }]);
  expect(html).toContain("<span>Read &amp; write</span>");
  expect(html).toContain("Read &amp; write uses");
  expect(html).toContain("API scopes for Mail");
  expect(html).not.toContain('name="access.mail" value="read"');
});

test("invalid choices can be corrected and the connection review includes tenant and renewal details", async () => {
  const { html, status } = await render([{ ...groups[0]!, section: "Messages" }], true);
  expect(status).toBe(400);
  expect(html).toContain('role="alert"');
  expect(html).toContain('class="section" open');
  expect(html).toContain("tenant&amp;test");
  expect(html).toContain("1 hour");
  expect(html).toContain('name="decision" value="cancel" formnovalidate');
});

test("only the identified write-capable scopes are called out for read-only tools", async () => {
  const { html } = await render([{
    id: "files", label: "Files", read: "View files.",
    readScopes: ["Files.Read.All", "Files.ReadWrite"], readRequiresWrite: ["Files.ReadWrite"],
  }]);
  const warning = /class="scope-alert">.*?<span>([^<]*)/.exec(html)![1]!;
  expect(warning).toContain("Files.ReadWrite");
  expect(warning).not.toContain("Files.Read.All");
});
