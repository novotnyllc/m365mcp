import assert from "node:assert/strict";
import { auth, fixture, issuer } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, describeChoice, groupChoice, renderChoices, review, startSummary, subtitle } from "../../apps/m365/src/consent.ts";
import { sampleRights } from "../../apps/m365/test/picker-fixture.ts";
import { ScopeFerryAuthority } from "../../apps/scope-ferry/src/index.ts";
import { intercept, signInButton } from "./browser-driver.mjs";

export const desktop = { width: 1360, height: 900 };
export const phone = { width: 390, height: 844 };
export const narrow = { width: 320, height: 640 };
const product = "Productivity Connector";
const summary = "Connect your Microsoft 365 work account.";
export const allow = 'button[value="allow"]';

export async function picker(t, browser, options = {}) {
  const {
    rights = sampleRights, viewport = desktop, colorScheme = "light", javaScriptEnabled = true,
    name = "Alex Morgan", pending = [], ferry = false, locale = "en-US",
  } = options;
  const client = options.connectionCheck ? { client_id: issuer + "/clients/connection-check.json" } : {};
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const scopes = [...new Set([...(ferry ? [] : baseScopes), ...rights.flatMap(right => right.scopes)])];
  Object.assign(f.tenant, {
    label: options.organization ?? "Example Organization", rights: options.permitted ?? rights.map(right => right.id),
    reviewed: scopes, approved: scopes.filter(scope => !pending.includes(scope)),
  });
  if (!ferry) {
    Object.assign(f.options, {
      rights, baseScopes, name: product, startSummary, subtitle, choiceAssets, describeChoice, groupChoice, renderChoices, review,
      audience: "https://graph.microsoft.com",
    });
    f.restart();
  }
  const broker = ferry ? new ScopeFerryAuthority({ storage: f.db }, {
    ...f.env, BROKER_POLICY: JSON.stringify(f.policy), BACKEND_APP_ID: crypto.randomUUID(),
    BACKEND: { fetch: () => assert.fail("Unexpected backend call during consent") },
    BACKEND_OIDC: { getToken: () => assert.fail("Unexpected backend authentication during consent") },
  }) : f.broker;
  let prior = options.prior && (await f.connect(options.prior)).access_token;
  let result;
  const page = await browser.newPage({
    viewport, colorScheme, javaScriptEnabled, isMobile: viewport.width < 500, reducedMotion: "reduce", locale,
  });
  page.setDefaultTimeout(4000);
  if (options.fontSize) {
    const session = await page.context().newCDPSession(page);
    await session.send("Page.setFontSizes", { fontSizes: { standard: options.fontSize } });
  }
  if (options.blockStorage) await page.addInitScript(() => {
    Object.defineProperty(window, "localStorage", { get() { throw new DOMException("Denied", "SecurityError"); } });
  });
  const errors = [];
  page.on("pageerror", () => errors.push("script error"));
  page.on("console", m => { if (/content security policy/i.test(m.text())) errors.push("CSP violation"); });
  await intercept(page, async (url, { method, headers, postData }) => {
    if (url.origin === "https://login.microsoftonline.com") {
      const delegated = url.searchParams.get("scope").split(" ").includes("offline_access");
      const location = delegated && options.decline
        ? url.searchParams.get("redirect_uri") + "?" + new URLSearchParams({ state: url.searchParams.get("state"), error: "access_denied" })
        : f.upstream.callback(url.href, { name, email: "alex@example.test" });
      return new Response(null, { status: 303, headers: { location } });
    }
    if (url.origin + url.pathname === auth.redirect_uri) {
      if (options.exchange && url.searchParams.has("code")) {
        assert.equal(url.searchParams.get("state"), auth.state);
        assert.equal(url.searchParams.get("iss"), issuer);
        const response = await f.exchange(url.searchParams.get("code"), client);
        assert.equal(response.status, 200);
        result = (await response.json()).access_token;
        return new Response("Connected");
      }
      assert.deepEqual(Object.fromEntries(url.searchParams), { state: auth.state, iss: issuer, error: "access_denied" });
      return new Response("Canceled");
    }
    assert.equal(url.origin, issuer);
    const request = new Request(url, { method, headers, body: postData });
    if (prior && url.pathname === "/authorize") return broker.authorizeReplacement(request, prior);
    return broker.fetch(request);
  });
  const start = () => page.goto(issuer + "/authorize?" + new URLSearchParams({ ...auth, ...client }));
  await start();
  const intro = await page.locator("main").innerText();
  assert.ok(intro.includes(ferry ? "Sample Workspace" : product) && intro.includes(options.connectionCheck ? "Connection check" : "Codex"));
  if (!ferry && locale === "en-US") assert.ok(intro.includes(summary));
  if (!ferry) {
    const byLocale = { "en-US": "For Microsoft 365", "es-ES": "Para Microsoft 365", "ja-JP": "Microsoft 365 向け" };
    assert.ok(intro.includes(byLocale[locale]));
  }
  await signInButton(page, locale);
  t.after(async () => {
    await page.close();
    assert.deepEqual(errors, []);
  });
  return {
    page, prior, f,
    async connected() {
      assert.ok(result);
      const grant = await f.call(result);
      assert.equal(grant.status, 200);
      return grant.json();
    },
    async disconnected() {
      assert.ok(prior);
      assert.equal((await f.call(prior)).status, 401);
    },
    async reconnect() {
      assert.ok(result);
      prior = result;
      result = undefined;
      await start();
    },
  };
}

export async function openGroup(page, area) {
  const group = page.locator(`[data-workload="${area}"]`);
  const toggle = group.locator("button[data-expand]");
  if (await toggle.getAttribute("aria-expanded") === "false") await toggle.click();
  return group;
}

export async function selected(page) {
  return page.locator('input[name="right"]:checked').evaluateAll(inputs => inputs.map(i => i.value).sort());
}

export async function checkAppearance(page, dark) {
  const actual = await page.evaluate(() => {
    const rgb = getComputedStyle(document.body).color.match(/\d+/g).map(Number);
    return rgb[1] > 128;
  });
  assert.equal(actual, dark);
}
