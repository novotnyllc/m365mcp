import http from "node:http";
import { expect, test } from "vitest";
import { consentPage, type ConsentGroup } from "../src/http/consent-page.ts";
import { listen } from "./web.ts";

const groups: ConsentGroup[] = [
  { id: "mail", label: "Mail", read: "Read messages.", write: "Delete messages." },
  { id: "send", label: "Send mail", write: "Send on your behalf." },
  { id: "people", label: "People", read: "View <contacts> & coworkers." },
  { id: "advanced", label: "Advanced", read: "Search across areas.", write: "Batch actions.", requiresAll: true },
];

async function render(policy?: ConsentGroup[]) {
  const data = {
    client_id: "https://example.org/client",
    redirect_uri: "https://example.org/callback",
    csrf: "synthetic",
    label: '"></style><script>alert(1)</script>',
  };
  const origin = await listen(
    http.createServer((_req, res) => consentPage(res, data, [{ name: "Lookup", origin: "https://example.org" }], policy)),
  );
  const response = await fetch(origin);
  return { html: await response.text(), csp: response.headers.get("content-security-policy")! };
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
  expect(generic.html).toContain('name="preset" value="Lookup" checked');
  expect(generic.html).not.toContain("Microsoft 365");
});

test("a restricted catalog only offers shortcuts for the supported actions", async () => {
  const delivery = await render([{ id: "send", label: "Dispatch", write: "Send the order." }]);
  expect(delivery.html).not.toContain('data-set="read"');
  expect(delivery.html).toContain('data-set="write"');
  expect(delivery.html).not.toContain("Microsoft 365");
  expect(delivery.html).not.toContain("send mail");
  const lookup = await render([{ id: "items", label: "Inventory", read: "List stock." }]);
  expect(lookup.html).not.toContain('data-set="write"');
  expect(lookup.html).toContain('data-set="read"');
});
