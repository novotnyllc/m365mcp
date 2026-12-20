import assert from "node:assert/strict";
import test from "node:test";
import { auth, fixture, issuer, tid } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, describeChoice, renderChoices, review, startSummary, subtitle } from "../../apps/m365/src/consent.ts";
import { sampleRights } from "../../apps/m365/test/picker-fixture.ts";
import { rights as ferryRights } from "../../apps/scope-ferry/src/backend.ts";
import { ScopeFerryAuthority } from "../../apps/scope-ferry/src/index.ts";
import { capture, contrast, intercept, launch, signInButton, tabTo } from "./browser-driver.mjs";

// Run node scripts/test/browser-picker.mjs with the Playwright Chromium headless shell installed.
// Set CONSENT_SCREENSHOTS to an existing private directory for local visual inspection.
const desktop = { width: 1360, height: 900 };
const phone = { width: 390, height: 844 };
const narrow = { width: 320, height: 640 };
const mailRights = sampleRights.filter(right => right.id.startsWith("mail."));
const product = "Productivity Connector";
const summary = "Connect your Microsoft 365 work account.";
const allow = 'button[value="allow"]';

async function picker(t, browser, options = {}) {
  const {
    rights = sampleRights, viewport = desktop, colorScheme = "light", javaScriptEnabled = true,
    name = "Alex Morgan", pending = [], ferry = false, locale = "en-US",
  } = options;
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const scopes = [...new Set([...(ferry ? [] : baseScopes), ...rights.flatMap(right => right.scopes)])];
  Object.assign(f.tenant, {
    label: "Example Organization", rights: options.permitted ?? rights.map(right => right.id),
    reviewed: scopes, approved: scopes.filter(scope => !pending.includes(scope)),
  });
  if (!ferry) {
    Object.assign(f.options, {
      rights, baseScopes, name: product, startSummary, subtitle, choiceAssets, describeChoice, renderChoices, review,
      audience: "https://graph.microsoft.com",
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
    viewport, colorScheme, javaScriptEnabled, isMobile: viewport.width < 500, reducedMotion: "reduce", locale,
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
      assert.deepEqual(Object.fromEntries(url.searchParams), { state: auth.state, iss: issuer, error: "access_denied" });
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
  return { page, prior, f };
}

async function removalReceipt(page, name, heading) {
  assert.ok(await page.getByRole("heading", { name: heading }).isVisible());
  assert.equal(new URL(page.url()).origin, issuer);
  const back = page.getByRole("link", { name: "Return to Codex" });
  assert.ok(await back.isVisible());
  await capture(page, name + "-receipt");
  await back.click();
  assert.equal(await page.locator("body").innerText(), "Canceled");
}

async function openGroup(page, area) {
  const group = page.locator(`[data-workload="${area}"]`);
  const toggle = group.locator("button[data-expand]");
  if (await toggle.getAttribute("aria-expanded") === "false") await toggle.click();
  return group;
}

async function selected(page) {
  return page.locator('input[name="right"]:checked').evaluateAll(inputs => inputs.map(i => i.value).sort());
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
          await contrast(page);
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
          assert.match(review, /Codex and its model can see your results and account ID/);
          assert.match(review, /name, email and organization/);
          assert.match(review, /Codex can read selected data without asking again/);
          assert.match(review, /approve each change separately/);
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
          assert.doesNotMatch(revised, /Edit To Do lists|Edit plans|approve each change separately/);
          await capture(page, tag + "-revised");
        });
      }
    }
  } finally {
    await browser.close();
  }
});

test("Mail programs require eligible read access and disclose effective access changes", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const dormant = ["mail.programs"];
  const active = ["mail.programs", "mail.read"];
  for (const [tag, prior, read, marker, warning] of [
    ["inactive", undefined, false, "Inactive", /selected but inactive/],
    ["resume", dormant, true, "Will turn on", /also turns on.*clear Run JavaScript on mail/],
    ["suspend", active, false, "Inactive", /stops JavaScript programs immediately.*turn back on/],
  ]) {
    await t.test(tag, async t => {
      const { page } = await picker(t, browser, { prior, rights: mailRights, viewport: phone });
      await page.locator(allow).click();
      const mail = await openGroup(page, "mail");
      if (!prior) await mail.locator('input[value="mail.programs"]').check();
      await mail.locator('input[value="mail.read"]').setChecked(read);
      assert.equal(await mail.locator("[data-requires]:visible").innerText(), marker);
      assert.deepEqual(await selected(page), read ? active : dormant);
      await capture(page, tag + "-picker");
      await mail.locator("[data-expand]").click();
      assert.ok((await mail.innerText()).includes(marker));
      await capture(page, tag + "-collapsed");
      await page.locator(allow).click();
      const text = await page.locator("main").innerText();
      assert.match(text, warning);
      assert.equal(text.includes("without asking again"), read);
      assert.ok(!text.includes("approve each change separately"));
      await capture(page, tag + "-review");
    });
  }

  for (const options of [{ permitted: ["mail.send", "mail.programs"] }, { pending: ["Mail.Read"] }]) {
    await t.test(options.pending ? "Read pending" : "Read ineligible", async t => {
      const { page } = await picker(t, browser, { ...options, rights: mailRights, viewport: phone });
      await page.locator(allow).click();
      assert.equal(await page.locator('input[value="mail.programs"]').count(), 0);
      const send = page.locator('input[value="mail.send"]');
      await send.check();
      // Submit an unavailable choice through the real form. A stale or altered client cannot grant it.
      await send.evaluate(box => {
        const extra = box.cloneNode();
        extra.value = "mail.programs";
        extra.checked = true;
        box.after(extra);
      });
      const [response] = await Promise.all([page.waitForResponse(r => r.request().method() === "POST"), page.locator(allow).click()]);
      assert.equal(response.status(), 400);
      assert.match(await page.locator("main").innerText(), /invalid_request/);
      assert.equal(await page.locator(allow).count(), 0);
    });
  }
});

test("Localized sign-in, selection, review and edit at narrow width", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  for (const [locale, sample, mail, heading, shared] of [
    ["es-ES", "Leer el ejemplo", "Leer correo", "Revisa el acceso de Codex", "comparten automáticamente"],
    ["ja-JP", "サンプルを読み取る", "メールの読み取り", "Codex のアクセス権を確認", "自動的に共有"],
  ]) {
    for (const ferry of [true, false]) {
      const tag = locale + (ferry ? "-sample" : "-mail");
      await t.test(tag, async t => {
        const { page } = await picker(t, browser, {
          locale, ferry, viewport: narrow, colorScheme: ferry ? "dark" : "light", rights: ferry ? ferryRights : mailRights,
        });
        await capture(page, tag + "-start");
        await page.locator(allow).click();
        const label = ferry ? sample : mail;
        const right = page.getByRole("checkbox", { name: new RegExp("^" + label) });
        await right.check();
        await capture(page, tag + "-picker");
        await page.locator(allow).click();
        assert.ok(await page.getByRole("heading", { name: heading }).isVisible());
        const text = await page.locator("main").innerText();
        assert.ok(text.includes(label));
        if (!ferry) assert.ok(text.includes(shared));
        await capture(page, tag + "-review");
        await page.locator('button[value="edit"]').click();
        assert.ok(await right.isChecked());
      });
    }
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
        assert.equal(review.includes("Keep selection"), retainDraft);
        assert.equal(review.includes("stop working immediately"), !retainDraft);
        await capture(page, label + "-review");
        await page.getByRole("button", { name: "Remove and continue" }).click();
        const receipt = await page.locator("main").innerText();
        assert.match(receipt, /File mail/);
        assert.match(receipt, /No new access was added/);
        assert.equal(receipt.includes("Edit existing drafts"), !retainDraft);
        await removalReceipt(page, label, retainDraft ? "Access reduced" : "Connection revoked");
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
          assert.match(await page.locator("main").innerText(), /Read mail/);
          await removalReceipt(page, "revoke", "Connection revoked");
          assert.equal((await f.call(prior)).status, 401);
        } else {
          assert.match(await page.locator("main").innerText(), /No access selected/);
          assert.equal(await page.locator(allow + ":enabled").count(), 0);
        }
      });
    }
    await t.test("Keyboard selection and visible focus with forced colors", async t => {
      const { page } = await picker(t, browser, { viewport: narrow, rights: mailRights });
      await page.emulateMedia({ forcedColors: "active" });
      await tabTo(page, page.locator(allow));
      await capture(page, "forced-start");
      await page.keyboard.press("Enter");
      const read = page.getByRole("button", { name: "Read", exact: true });
      await read.waitFor();
      await tabTo(page, read);
      await page.keyboard.press("Space");
      assert.deepEqual(await selected(page), ["mail.read"]);
      await capture(page, "forced-picker");
      await tabTo(page, page.locator(allow));
      await page.keyboard.press("Enter");
      await page.getByRole("button", { name: "Edit choices" }).waitFor();
      await capture(page, "forced-review");
    });
    for (const [tag, options] of [
      ["no-script", { javaScriptEnabled: false, colorScheme: "dark" }],
      ["long", { name: "Long".repeat(60) + "<b>", blockStorage: true }],
      ["pending", { pending: ["Mail.Send"] }],
      ["empty", { rights: [] }],
      ["pending-only", { rights: mailRights, pending: ["Mail.Send", "Mail.Read", "Mail.ReadWrite"] }],
      ["sample", { ferry: true, rights: ferryRights }],
      ["sample-desktop", { ferry: true, rights: ferryRights, colorScheme: "dark", viewport: desktop }],
    ]) {
      await t.test(tag, async t => {
        const { page } = await picker(t, browser, { viewport: narrow, ...options });
        if (options.ferry || tag === "long") await capture(page, tag + "-start");
        if (options.blockStorage) {
          await page.getByRole("combobox", { name: /Appearance/ }).selectOption("dark");
          await checkAppearance(page, true);
        }
        await page.locator(allow).click();
        if (tag === "empty" || tag === "pending-only") {
          const state = await page.locator("main").innerText();
          assert.match(state, tag === "empty" ? /No access options/ : /administrator/i);
          assert.ok(await page.getByRole("button", { name: "Cancel" }).isVisible());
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
        if (options.ferry) await contrast(page);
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
          assert.doesNotMatch(await page.locator("main").textContent(), /alex@example|LongLong/);
          assert.match(await page.locator("main").innerText(), /If you confirmed any removals, they still apply/);
          await capture(page, "error");
          const params = new URLSearchParams({ admin_consent: "True", state: "admin." + "a".repeat(43), tenant: tid });
          const admin = await page.goto(issuer + "/oauth/callback?" + params);
          assert.equal(admin.status(), 200);
          assert.match(await page.locator("main").innerText(), /cannot confirm consent/);
          await capture(page, "admin-return");
        }
      });
    }
  } finally {
    await browser.close();
  }
});
