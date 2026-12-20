import assert from "node:assert/strict";
import test from "node:test";
import { auth, fixture, issuer, tid } from "@m365mcp/broker/test/flow.mjs";
import { choiceAssets, renderChoices } from "../../apps/m365/src/consent.ts";
import { sampleRights } from "../../apps/m365/test/picker-fixture.ts";
import { rights as ferryRights } from "../../apps/scope-ferry/src/backend.ts";
import { ScopeFerryAuthority } from "../../apps/scope-ferry/src/index.ts";
import { capture, intercept, launch } from "./browser-driver.mjs";

// Run node scripts/test/browser-picker.mjs with the Playwright Chromium headless shell installed.
// Set CONSENT_SCREENSHOTS to an existing private directory for local visual inspection.
const desktop = { width: 1360, height: 900 };
const phone = { width: 390, height: 844 };
const narrow = { width: 320, height: 640 };
const product = "Productivity Connector";
const summary = "Connect your Microsoft 365 work account.";
const allow = 'button[value="allow"]';

async function picker(t, browser, options = {}) {
  const {
    rights = sampleRights, viewport = desktop, colorScheme = "light", javaScriptEnabled = true,
    name = "Alex Morgan", pending = [], ferry = false,
  } = options;
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const scopes = [...new Set(rights.flatMap(right => right.scopes))];
  Object.assign(f.tenant, {
    label: "Example Organization", rights: rights.map(right => right.id),
    reviewed: scopes, approved: scopes.filter(scope => !pending.includes(scope)),
  });
  if (!ferry) {
    Object.assign(f.options, {
      rights, name: product, startSummary: summary, choiceAssets, renderChoices, audience: "https://graph.microsoft.com",
    });
    f.restart();
  }
  const broker = ferry ? new ScopeFerryAuthority({ storage: f.db }, {
    ...f.env, BROKER_POLICY: JSON.stringify(f.policy), BACKEND_APP_ID: crypto.randomUUID(),
    BACKEND: { fetch: () => assert.fail("Unexpected backend call during consent") },
    BACKEND_OIDC: { getToken: () => assert.fail("Unexpected backend authentication during consent") },
  }) : f.broker;
  const prior = options.prior && (await f.connect(options.prior)).access_token;
  const page = await browser.newPage({
    viewport, colorScheme, javaScriptEnabled, isMobile: viewport.width < 500, reducedMotion: "reduce", locale: "en-US",
  });
  page.setDefaultTimeout(4000);
  if (options.blockStorage) await page.addInitScript(() => {
    Object.defineProperty(window, "localStorage", { get() { throw new DOMException("Denied", "SecurityError"); } });
  });
  const errors = [];
  page.on("pageerror", () => errors.push("script error"));
  page.on("console", m => { if (/content security policy/i.test(m.text())) errors.push("CSP violation"); });
  await intercept(page, (url, { method, headers, postData }) => {
    if (url.origin === "https://login.microsoftonline.com") {
      const delegated = url.searchParams.get("scope").split(" ").includes("offline_access");
      const location = delegated && options.decline
        ? url.searchParams.get("redirect_uri") + "?" + new URLSearchParams({ state: url.searchParams.get("state"), error: "access_denied" })
        : f.upstream.callback(url.href, { name, email: "alex@example.test" });
      return new Response(null, { status: 303, headers: { location } });
    }
    if (url.origin + url.pathname === auth.redirect_uri) {
      assert.equal(url.searchParams.get("error"), "access_denied");
      return new Response("Canceled");
    }
    assert.equal(url.origin, issuer);
    const request = new Request(url, { method, headers, body: postData });
    if (prior && url.pathname === "/authorize") return broker.authorizeReplacement(request, prior);
    return broker.fetch(request);
  });
  await page.goto(issuer + "/authorize?" + new URLSearchParams(auth));
  const intro = await page.locator("main").innerText();
  assert.ok(intro.includes(ferry ? "Sample Workspace" : product) && intro.includes("Codex"));
  if (!ferry) assert.ok(intro.includes(summary));
  t.after(async () => {
    await page.close();
    assert.deepEqual(errors, []);
  });
  return { page, prior, f };
}

async function openGroup(page, area) {
  const group = page.locator(`[data-workload="${area}"]`);
  const toggle = group.locator("button[data-expand]");
  if (await toggle.getAttribute("aria-expanded") === "false") await toggle.click();
  return group;
}

async function tabTo(page, target) {
  for (let i = 0; i < 50; i++) {
    await page.keyboard.press("Tab");
    const hidden = await page.evaluate(() => {
      const el = document.activeElement;
      const { x, y, width, height } = el.getBoundingClientRect();
      const visible = el.matches(":focus-visible") && parseFloat(getComputedStyle(el).outlineWidth) >= 2 &&
        el.contains(document.elementFromPoint(x + width / 2, y + height / 2));
      return visible ? null : [el.tagName, el.textContent.slice(0, 50), x, y];
    });
    assert.equal(hidden, null, "Keyboard focus must be visible and unobscured");
    if (await target.evaluate(el => el.matches(":focus-visible"))) return;
  }
  assert.fail("Control not reachable by keyboard");
}

async function selected(page) {
  return page.locator('input[name="right"]:checked').evaluateAll(inputs => inputs.map(i => i.value).sort());
}

// Resolve solid and translucent CSS colors in Chromium before checking visible text.
async function contrast(page) {
  const issues = await page.evaluate(() => {
    const context = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
    function paint(css) {
      context.fillStyle = css;
      context.fillRect(0, 0, 1, 1);
    }
    function luminance() {
      const [r, g, b] = Array.from(context.getImageData(0, 0, 1, 1).data, n =>
        n <= 10 ? n / 3294.6 : ((n / 255 + 0.055) / 1.055) ** 2.4);
      return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
    }
    const failed = [];
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
      const el = text.parentElement;
      if (!text.data.trim() || !el.checkVisibility() || el.closest(":disabled,option")) continue;
      const ancestors = [];
      for (let parent = el; parent; parent = parent.parentElement) ancestors.unshift(getComputedStyle(parent).backgroundColor);
      context.clearRect(0, 0, 1, 1);
      ancestors.forEach(paint);
      const bg = luminance();
      const style = getComputedStyle(el);
      paint(style.color);
      const fg = luminance();
      const ratio = Math.max(bg, fg) / Math.min(bg, fg);
      const size = parseFloat(style.fontSize);
      const large = size >= 24 || (size >= 18.67 && Number(style.fontWeight) >= 700);
      if (ratio < (large ? 3 : 4.5)) failed.push([el.tagName, el.className, ratio.toFixed(2)]);
    }
    return failed;
  });
  assert.deepEqual(issues, []);
}

async function checkAppearance(page, dark) {
  const actual = await page.evaluate(() => {
    const rgb = getComputedStyle(document.body).color.match(/\d+/g).map(Number);
    return rgb[1] > 128;
  });
  assert.equal(actual, dark);
}

test("System appearance, keyboard selection, separate sensitive rights and exact review", async t => {
  const browser = await launch();
  try {
    for (const viewport of [desktop, phone]) {
      for (const colorScheme of ["light", "dark"]) {
        const size = viewport === phone ? "phone" : "desktop";
        const tag = size + "-" + colorScheme;
        await t.test(tag, async t => {
          const { page } = await picker(t, browser, { viewport, colorScheme });
          const dark = colorScheme === "dark";
          await checkAppearance(page, dark);
          await capture(page, tag + "-start");
          const appearance = page.getByRole("combobox", { name: /Appearance/ });
          assert.equal(await appearance.inputValue(), "system");
          await appearance.selectOption(dark ? "light" : "dark");
          await checkAppearance(page, !dark);
          await page.reload();
          await checkAppearance(page, !dark);
          await appearance.selectOption("system");
          assert.ok(await page.evaluate(() => Object.values(localStorage).every(value => value === "system")));
          await tabTo(page, page.locator(allow));
          await page.keyboard.press("Enter");
          await page.locator("[data-workload]").first().waitFor();
          await checkAppearance(page, dark);
          assert.equal(await page.locator("[data-workload]").count(), 10);
          assert.deepEqual(await selected(page), []);
          assert.equal(await page.locator('[data-preset="read"]:visible').count(), 10);
          await capture(page, tag + "-topics");
          const displayed = await page.locator("main").innerText();
          assert.ok(displayed.includes("Example Organization") && !displayed.includes(tid));
          const details = page.getByText("Account details", { exact: true });
          await details.click();
          assert.ok((await page.locator("main").innerText()).includes(tid));
          await details.click();

          const mail = await openGroup(page, "mail");
          const preset = mail.locator('[data-preset="write"]');
          await tabTo(page, preset);
          await page.keyboard.press("Space");
          assert.equal(await preset.getAttribute("aria-pressed"), "true");
          const checked = await selected(page);
          assert.ok(checked.includes("mail.read") && checked.includes("mail.editDraft"));
          assert.ok(!checked.includes("mail.send") && !checked.includes("mail.programs"));
          await capture(page, tag + "-mail");
          await contrast(page);
          assert.equal(await mail.locator('[data-subgroup="drafts"] option[value="read"]').count(), 0);
          assert.equal(await page.locator('[data-workload="calendar"] [data-preset="write"]').count(), 0);
          const off = mail.locator('[data-preset="off"]');
          await off.click();
          await mail.locator('input[value="mail.send"]').check();
          assert.deepEqual(await selected(page), ["mail.send"]);
          assert.equal(await mail.locator("[data-state]:visible").innerText(), "Mixed");
          await mail.locator("[data-expand]").click();
          assert.match(await mail.innerText(), /Send new message/);
          await capture(page, tag + "-send-only");
          await openGroup(page, "mail");
          await mail.locator('[data-subgroup="messages"] select').selectOption("read");
          assert.deepEqual(await selected(page), ["mail.read", "mail.send"]);
          await mail.locator('[data-preset="read"]').click();
          assert.deepEqual(await selected(page), ["mail.read"]);
          await off.click();
          assert.deepEqual(await selected(page), []);
          const tasks = await openGroup(page, "tasks");
          await tasks.locator('[data-preset="write"]').click();
          const planner = tasks.getByRole("combobox", { name: "Planner" });
          assert.equal(await planner.inputValue(), "write");
          await planner.selectOption("read");
          const draft = ["tasks.planner.read", "tasks.todo.read", "tasks.todo.write"];
          assert.deepEqual(await selected(page), draft);
          assert.equal(await tasks.locator("[data-state]:visible").innerText(), "Mixed");
          await capture(page, tag + "-mixed");
          await tabTo(page, page.locator(allow));
          await page.keyboard.press("Enter");
          await page.getByRole("button", { name: "Edit choices" }).waitFor();
          const review = await page.locator("main").innerText();
          assert.match(review, /Edit To Do lists/);
          assert.match(review, /Read plans/);
          assert.doesNotMatch(review, /Edit plans|Send new message/);
          await capture(page, tag + "-review");
          await contrast(page);
          const edit = page.getByRole("button", { name: "Edit choices" });
          await tabTo(page, edit);
          await page.keyboard.press("Enter");
          await tasks.waitFor();
          assert.deepEqual(await selected(page), draft);
          await openGroup(page, "tasks");
          await tasks.locator('input[value="tasks.todo.write"]').uncheck();
          await page.locator(allow).click();
          const revised = await page.locator("main").innerText();
          assert.match(revised, /Read To Do lists/);
          assert.doesNotMatch(revised, /Edit To Do lists|Edit plans/);
          await capture(page, tag + "-revised");
        });
      }
    }
  } finally {
    await browser.close();
  }
});

test("Narrow screens, pending approval, long fields, no script and Sample Workspace", async t => {
  const browser = await launch();
  try {
    for (const retainDraft of [true, false]) {
      await t.test(retainDraft ? "Reduce and cancel" : "Replace all and cancel", async t => {
        const { page, prior, f } = await picker(t, browser, {
          viewport: phone, prior: ["mail.move", "mail.editDraft"], decline: true,
        });
        await page.locator(allow).click();
        await page.locator('input[value="mail.move"]').uncheck();
        if (!retainDraft) await page.locator('input[value="mail.editDraft"]').uncheck();
        await page.locator('input[value="mail.send"]').check();
        const label = retainDraft ? "reduce" : "replace";
        await capture(page, label + "-picker");
        await page.locator(allow).click();
        const review = await page.locator("main").innerText();
        assert.match(review, /even if you cancel at Microsoft/);
        assert.equal(review.includes("Keep access"), retainDraft);
        assert.equal(review.includes("stop working immediately"), !retainDraft);
        await capture(page, label + "-review");
        await page.getByRole("button", { name: "Remove and continue" }).click();
        assert.equal(await page.locator("body").innerText(), "Canceled");
        const remaining = await f.call(prior);
        if (retainDraft) assert.deepEqual((await remaining.json()).rights, ["mail.editDraft"]);
        else assert.equal(remaining.status, 401);
      });
    }
    for (const replacing of [false, true]) {
      await t.test(replacing ? "Revoke all access" : "No access selected", async t => {
        const { page, prior, f } = await picker(t, browser, { viewport: phone, prior: replacing ? ["mail.read"] : undefined });
        await page.locator(allow).click();
        if (prior) {
          assert.deepEqual(await selected(page), ["mail.read"]);
          await page.locator('[data-workload="mail"] [data-preset="off"]').click();
        }
        await page.locator(allow).click();
        assert.ok(await page.getByRole("button", { name: "Edit choices" }).isVisible());
        await capture(page, prior ? "revoke" : "unselected");
        if (prior) {
          assert.equal((await f.call(prior)).status, 200);
          await page.getByRole("button", { name: "Revoke access" }).click();
          assert.equal((await f.call(prior)).status, 401);
        } else {
          assert.match(await page.locator("main").innerText(), /No access selected/);
          assert.equal(await page.locator(allow + ":enabled").count(), 0);
        }
      });
    }
    for (const [tag, options] of [
      ["no-script", { javaScriptEnabled: false, colorScheme: "dark" }],
      ["long", { name: "Long".repeat(60) + "<b>", blockStorage: true }],
      ["pending", { pending: ["Mail.Send"] }],
      ["empty", { rights: [] }],
      ["sample", { ferry: true, rights: ferryRights }],
      ["sample-desktop", { ferry: true, rights: ferryRights, colorScheme: "dark", viewport: desktop }],
    ]) {
      await t.test(tag, async t => {
        const { page } = await picker(t, browser, { viewport: narrow, ...options });
        if (options.ferry) await capture(page, tag + "-start");
        if (options.blockStorage) {
          await page.getByRole("combobox", { name: /Appearance/ }).selectOption("dark");
          await checkAppearance(page, true);
        }
        await page.locator(allow).click();
        if (tag === "empty") {
          assert.equal(await page.locator('input[name="right"]').count(), 0);
          assert.equal(await page.locator(allow + ":enabled").count(), 0);
          await capture(page, tag);
          return;
        }
        if (!options.ferry) await openGroup(page, "mail");
        if (options.pending) {
          assert.equal(await page.locator('input[value="mail.send"]:enabled').count(), 0);
          assert.match(await page.locator("main").innerText(), /administrator/i);
        }
        if (options.javaScriptEnabled === false) {
          assert.equal(await page.locator("[data-preset]:visible").count(), 0);
          await checkAppearance(page, true);
        }
        if (tag === "long") {
          await checkAppearance(page, false);
          assert.ok((await page.locator("main").textContent()).includes(options.name));
        }
        const label = options.ferry ? "Read the sample" : "Read mail";
        await page.getByRole("checkbox", { name: new RegExp("^" + label) }).check();
        await capture(page, tag + "-picker");
        await page.locator(allow).click();
        const review = await page.locator("main").innerText();
        assert.ok(review.includes(label));
        if (options.pending) assert.doesNotMatch(review, /Mail\.Send|Send new message/);
        await capture(page, tag + "-review");
        if (options.javaScriptEnabled === false || options.ferry) {
          await page.getByRole("button", { name: "Edit choices" }).click();
          assert.deepEqual(await selected(page), [options.ferry ? "fixture.read" : "mail.read"]);
          await page.locator('button[value="cancel"]').click();
          assert.equal(await page.locator("body").innerText(), "Canceled");
        }
        if (tag === "long") {
          await page.emulateMedia({ forcedColors: "active" });
          await capture(page, "forced-colors");
          await page.emulateMedia({ forcedColors: "none" });
          const bad = await page.goto(issuer + "/oauth/callback?state=invalid");
          assert.equal(bad.status(), 400);
          await capture(page, "error");
          const params = new URLSearchParams({ admin_consent: "True", state: "admin." + "a".repeat(43), tenant: tid });
          const admin = await page.goto(issuer + "/oauth/callback?" + params);
          assert.equal(admin.status(), 200);
          await capture(page, "admin-return");
        }
      });
    }
  } finally {
    await browser.close();
  }
});
