import assert from "node:assert/strict";
import test from "node:test";
import { release } from "../../apps/m365/src/release-selection.ts";
import { programRight } from "../../apps/m365/src/program-policy.ts";
import { describeChoice, groupChoice } from "../../apps/m365/src/consent.ts";
import { capture, launch, tabTo } from "./browser-driver.mjs";
import { allow, checkAppearance, desktop, narrow, openGroup, phone, picker, selected } from "./browser-picker-fixture.mjs";

// Run node scripts/test/browser-expanded.mjs. The release selection includes all optional
// programs. The broker fixture handles only synthetic consent, never a Graph operation.
const programs = [programRight, ...release.programRights];
const rights = [...release.rights, ...programs];
const ids = rights.map(right => right.id).sort();
const label = (id, locale) => describeChoice(rights.find(r => r.id === id), locale).label;
const box = (page, id) => page.locator('input[name="right"][value="' + id + '"]');

async function snapshot(page, name, target) {
  if (target) await target.evaluate(el => el.scrollIntoView({ block: "center" }));
  await capture(page, name, { viewportOnly: true });
}

async function start(t, browser, options) {
  const fixture = await picker(t, browser, { rights, exchange: true, ...options });
  const { page } = fixture;
  await page.locator(allow).click();
  assert.equal(await page.locator("[data-workload]").count(), 10);
  const rendered = await page.locator('input[name="right"]').evaluateAll(nodes => nodes.map(n => n.value).sort());
  assert.deepEqual(rendered, ids);
  return fixture;
}

async function measure(t, page, name) {
  const [height, footer] = await page.evaluate(() => {
    const actions = document.querySelector("footer");
    return [document.documentElement.scrollHeight,
      getComputedStyle(actions).position === "sticky" ? actions.offsetHeight : 0];
  });
  t.diagnostic(name + " height " + height + " CSS px, sticky footer " + footer + " CSS px");
}

test("Full static selection and review across language and display preferences", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  t.diagnostic(release.rights.length + " rights plus " + programs.length + " optional programs");
  for (const [tag, viewport, locale, colorScheme] of [
    ["desktop", desktop, "en-US", "light"],
    ["desktop-dark", desktop, "en-US", "dark"],
    ["phone", phone, "en-US", "dark"],
    ["phone-light", phone, "en-US", "light"],
    ["es", narrow, "es-ES", "light"],
    ["ja", narrow, "ja-JP", "dark"],
  ]) {
    await t.test(tag, async t => {
      const { page } = await start(t, browser, { viewport, locale, colorScheme });
      await checkAppearance(page, colorScheme === "dark");
      assert.deepEqual(await selected(page), []);
      await snapshot(page, tag + "-groups");
      await measure(t, page, tag + " collapsed");
      const search = page.getByRole("searchbox");
      const message = box(page, "mail.shared.message");
      await search.fill(label("mail.shared.message", locale));
      await search.press("Enter");
      assert.ok(await message.isVisible());
      assert.ok(await message.isDisabled());
      assert.equal(await page.locator("[data-preset]:visible, [data-level]:visible").count(), 0);
      await snapshot(page, tag + "-search");
      await search.press("Escape");
      assert.equal(await search.inputValue(), "");
      assert.ok(!await message.isVisible());
      const mail = await openGroup(page, "mail");
      await snapshot(page, tag + "-mail", mail.locator("[data-expand]"));
      await measure(t, page, tag + " Mail open");
      await box(page, "mail.send").check();
      await snapshot(page, tag + "-send", box(page, "mail.send"));
      await search.fill("unmatched-permission-7654");
      assert.ok(await page.locator("[data-empty]").isVisible());
      await snapshot(page, tag + "-empty-search", search);
      await page.locator("[data-clear]").click();
      assert.deepEqual(await selected(page), ["mail.send"]);
      assert.ok(await box(page, "mail.send").isVisible());
      const tasks = await openGroup(page, "tasks");
      const plannerRow = 'label.pick-row:has(> input[value="tasks.planner.programs"])';
      await snapshot(page, tag + "-planner", tasks.locator(plannerRow + " > input"));
      const details = tasks.locator(plannerRow + " + details.pick-needs");
      await details.locator("summary").click();
      assert.ok(await details.locator("p").isVisible());
      assert.ok((await details.innerText()).includes(label("tasks.planner.plans", locale)));
      await snapshot(page, tag + "-planner-reads", details.locator("summary"));
      await tasks.locator("[data-expand]").click();
      for (const area of ["calendar", "files"]) await openGroup(page, area);
      assert.equal(await box(page, "calendar.shared.programs").count(), 0);
      for (const id of ["calendar.groups.list", "calendar.shared.calendars", "calendar.groups.programs",
        "files.drives.list", "files.drive.root.children.list", "files.document.docx"]) {
        await box(page, id).check();
      }
      await snapshot(page, tag + "-document", box(page, "files.document.docx"));
      const choices = await selected(page);
      assert.equal(choices.length, 7);
      await page.locator(allow).click();
      await measure(t, page, tag + " seven-choice review");
      const section = page.locator('[data-review="selected"]');
      const labels = await section.locator(".permissions > li:visible > strong").allTextContents();
      assert.deepEqual(labels.sort(), rights.filter(r => choices.includes(r.id)).map(r => describeChoice(r, locale).label).sort());
      await snapshot(page, tag + "-review");
      const coverage = section.locator(".coverage li");
      assert.deepEqual(await coverage.allTextContents(), [label("calendar.groups.list", locale)]);
      await snapshot(page, tag + "-review-program", coverage);
      await snapshot(page, tag + "-review-content", page.getByText(label("files.document.docx", locale), { exact: true }));
      await snapshot(page, tag + "-review-confirm", page.locator(allow));
    });
  }
});

test("Mixed service totals include preset reads and long reviews link to every visible service", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  for (const [tag, viewport, locale, colorScheme, mixed, jump, back] of [
    ["desktop", desktop, "en-US", "light", "Mixed · Selected", "Jump to a service", "Back to services"],
    ["es", narrow, "es-ES", "dark", "Mixto · Seleccionadas", "Ir a un servicio", "Volver a los servicios"],
    ["ja", narrow, "ja-JP", "dark", "混在 · 選択済み", "サービスに移動", "サービス一覧に戻る"],
  ]) {
    await t.test(locale, async t => {
      const { page } = await start(t, browser, { viewport, locale, colorScheme, fontSize: tag === "ja" ? 32 : 16 });
      for (const preset of await page.locator("[data-preset]:last-child").all()) await preset.click();
      const photo = "people.profile.sizedPhoto";
      const people = page.locator('[data-workload="people"]');
      const read = people.locator('[data-preset="read"]');
      const count = await people.locator('input:checked').count();
      assert.ok(count > 1 && !await box(page, photo).isChecked());
      const search = page.getByRole("searchbox");
      await search.fill(label(photo, locale));
      await box(page, photo).check();
      await search.press("Escape");
      assert.equal(await people.locator("[data-expand]").getAttribute("aria-expanded"), "false");
      assert.equal(await read.getAttribute("aria-pressed"), "false");
      assert.equal(await people.locator("[data-state]").innerText(), mixed + " " + (count + 1));
      assert.equal(await people.locator("[data-summary]").innerText(), label(photo, locale));
      await snapshot(page, tag + "-mixed", people);
      const choices = await selected(page);
      const chosen = rights.filter(right => choices.includes(right.id));
      const services = Map.groupBy(chosen, right => groupChoice(right, locale).service);
      t.diagnostic((count + 1) + " People selections, " + choices.length + " overall");
      await page.locator(allow).click();
      const nav = page.getByRole("navigation", { name: jump });
      const links = nav.locator(".service-links a");
      assert.deepEqual((await links.allTextContents()).sort(),
        Array.from(services, ([name, group]) => name + " (" + group.length + ")").sort());
      const rows = page.locator(".permissions > li:visible > strong");
      assert.deepEqual((await rows.allTextContents()).sort(), chosen.map(right => describeChoice(right, locale).label).sort());
      await snapshot(page, tag + "-nav", nav);
      const link = links.last();
      await tabTo(page, link);
      await page.keyboard.press("Enter");
      const target = page.locator(await link.getAttribute("href"));
      assert.ok(await target.evaluate(el => el === document.activeElement));
      assert.equal(await target.textContent(), await link.textContent());
      await page.keyboard.press("Tab");
      assert.equal(await page.locator("a:focus").innerText(), back);
      await snapshot(page, tag + "-back");
      await page.keyboard.press("Enter");
      assert.equal(await page.locator("h2:focus").innerText(), jump);
      await tabTo(page, nav.locator('a[href="#review-permissions"]'));
      await page.keyboard.press("Enter");
      assert.ok(await page.locator("#review-permissions:focus").isVisible());
      await tabTo(page, page.locator('button[value="edit"]'));
      await page.keyboard.press("Enter");
      await search.waitFor();
      assert.deepEqual(await selected(page), choices);
      await read.click();
      assert.deepEqual(await selected(page), choices.filter(id => id !== photo));
      assert.ok(await people.locator("[data-state]").isHidden());
    });
  }
});

test("Review links work without scripts and preserve keyboard access to cancel and confirm", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page } = await start(t, browser, { javaScriptEnabled: false, viewport: narrow });
  await page.emulateMedia({ forcedColors: "active" });
  const reads = page.locator('input[data-access="read"]');
  for (let i = 0; i < 30; i++) await reads.nth(i).check();
  await page.locator(allow).click();
  assert.equal(await page.locator(".permissions > li:visible").count(), 30);
  assert.equal(await page.getByRole("navigation").count(), 0);
  await page.locator('button[value="edit"]').click();
  await reads.nth(30).check();
  await page.locator(allow).click();
  assert.equal(await page.locator(".permissions > li:visible").count(), 31);
  await tabTo(page, page.locator(".service-links a").first());
  await page.keyboard.press("Enter");
  assert.ok(await page.locator("h3:focus").isVisible());
  await page.keyboard.press("Tab");
  await page.keyboard.press("Enter");
  assert.ok(await page.locator("#review-services:focus").isVisible());
  await snapshot(page, "forced-nav");
  await tabTo(page, page.locator('a[href="#review-permissions"]'));
  await page.keyboard.press("Enter");
  for (const value of ["edit", "cancel", "allow"]) await tabTo(page, page.locator('button[value="' + value + '"]'));
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.press("Enter");
  await page.getByText("Canceled", { exact: true }).waitFor();
  assert.equal(await page.locator("body").innerText(), "Canceled");
});

test("Search counts disclosed choices even when all require administrator approval", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const reads = rights.filter(r => r.effect === "read" && !r.mode && !r.requiresAny && !r.requiresRights &&
    !r.requiresEligible && r.scopes.length && !r.scopes.includes("User.Read")).slice(0, 30);
  const permitted = reads.map(r => r.id);
  for (const locale of ["en-US", "es-ES", "ja-JP"]) {
    for (const onlyPending of [false, true]) {
      await t.test(locale + (onlyPending ? " all pending" : " one pending"), async t => {
        const pending = onlyPending ? [...new Set(reads.flatMap(r => r.scopes)), "Mail.Send"] : ["Mail.Send"];
        const { page } = await picker(t, browser, {
          rights, permitted: [...permitted, "mail.send"], viewport: narrow, locale, pending,
        });
        await page.locator(allow).click();
        assert.equal(await page.locator(".pick-pending li").count(), onlyPending ? 31 : 1);
        assert.equal(await page.locator('input[name="right"]').count(), onlyPending ? 0 : 30);
        assert.equal(await page.locator(allow).count(), onlyPending ? 0 : 1);
        const search = page.getByRole("searchbox");
        assert.ok(await search.isVisible());
        await tabTo(page, search);
        const send = label("mail.send", locale);
        await page.keyboard.insertText(send);
        await page.keyboard.press("Enter");
        assert.deepEqual(await page.locator(".pick-pending li:visible").allTextContents(), [send]);
        assert.equal(await page.getByRole("checkbox").count(), 0);
        if (onlyPending) await snapshot(page, locale + "-all-pending", search);
        await page.keyboard.press("Escape");
        assert.equal(await search.inputValue(), "");
        assert.deepEqual(await selected(page), []);
      });
    }
  }
  const { page } = await picker(t, browser, { rights, permitted, viewport: narrow });
  await page.locator(allow).click();
  assert.equal(await page.locator('input[name="right"]').count(), 30);
  assert.equal(await page.getByRole("searchbox").count(), 0);
});

test("Search discloses only matching administrator-pending labels and never selects them", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  for (const locale of ["en-US", "es-ES", "ja-JP"]) {
    await t.test(locale, async t => {
      const { page } = await picker(t, browser, {
        rights, pending: ["Mail.Send", "Files.ReadWrite"], prior: ["mail.read"], viewport: narrow, locale,
        colorScheme: locale === "ja-JP" ? "dark" : "light",
      });
      await page.locator(allow).click();
      const search = page.getByRole("searchbox");
      const mail = page.locator('[data-workload="mail"]');
      const pending = mail.locator(".pick-pending");
      const tally = page.locator("[data-tally]");
      const initial = await tally.innerText();
      const filtered = (total, outside) => ({
        "en-US": `${total} selected overall · ${outside} outside this search`,
        "es-ES": `Selección total ${total} · Fuera de la búsqueda ${outside}`,
        "ja-JP": `選択済み 全${total}件 · 検索結果外 ${outside}件`,
      })[locale];
      const send = label("mail.send", locale);
      const original = await pending.locator("li:visible").allTextContents();
      assert.ok(original.includes(send) && original.includes(label("mail.unsubscribe", locale)));
      await search.fill(send);
      assert.deepEqual(await pending.locator("li:visible").allTextContents(), [send]);
      assert.ok(await pending.locator("strong").isVisible());
      assert.ok(await page.locator("[data-empty]").isHidden());
      assert.equal(await pending.locator("input").count(), 0);
      assert.equal(await box(page, "mail.send").count(), 0);
      assert.equal(await mail.locator(".pick-row:visible").count(), 0);
      assert.equal(await tally.innerText(), filtered(1, 1));
      await snapshot(page, locale + "-pending-match", search);
      await search.fill("unmatched-permission-7654");
      assert.ok(await page.locator("[data-empty]").isVisible());
      assert.equal(await tally.innerText(), filtered(1, 1));
      await search.fill("mail.unsubscribe");
      assert.ok(await pending.isHidden());
      await search.fill(label("excel.functions.abs", locale));
      const excel = page.locator('[data-workload="excel"]');
      assert.ok(await excel.locator(".pick-pending").isVisible());
      assert.equal(await excel.locator("input, [data-go]:visible").count(), 0);
      await search.fill(label("mail.read", locale));
      assert.ok(await pending.isHidden());
      assert.ok(await mail.locator(".pick-wait").isHidden());
      assert.equal(await tally.innerText(), filtered(1, 0));
      await mail.locator("[data-expand]").click();
      assert.equal(await tally.innerText(), filtered(1, 0));
      await mail.locator("[data-expand]").click();
      await box(page, "mail.read").uncheck();
      assert.ok((await tally.innerText()).startsWith(filtered(0, 0)));
      await box(page, "mail.read").check();
      await search.fill("files.drives.list");
      const drive = box(page, "files.drives.list");
      await drive.check();
      assert.ok((await tally.innerText()).startsWith(filtered(2, 1)));
      await drive.uncheck();
      assert.equal(await tally.innerText(), filtered(1, 1));
      await page.locator("[data-clear]").click();
      assert.equal(await tally.innerText(), initial);
      await search.fill(send);
      await search.press("Escape");
      assert.equal(await tally.innerText(), initial);
      assert.deepEqual(await pending.locator("li:visible").allTextContents(), original);
      assert.deepEqual(await selected(page), ["mail.read"]);
      await page.locator(allow).click();
      assert.equal(await page.locator(".permissions > li").count(), 1);
    });
  }
});

test("Keyboard navigation, prerequisites and separate content approval", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page } = await start(t, browser, { viewport: narrow });
  await page.emulateMedia({ forcedColors: "active" });
  const group = page.locator('[data-workload="files"]');
  const toggle = group.locator("[data-expand]");
  await tabTo(page, toggle);
  await page.keyboard.press("Enter");
  const preset = group.getByRole("button", { name: "Read", exact: true });
  await tabTo(page, preset);
  await page.keyboard.press("Space");
  const metadata = await selected(page);
  assert.ok(metadata.includes("files.drive.item.get"));
  for (const id of ["files.document.docx", "files.document.xlsx", "files.textRange", "files.drive.root.search"]) {
    assert.ok(!metadata.includes(id));
  }
  assert.ok(!programs.some(p => metadata.includes(p.id)));
  await snapshot(page, "forced-focus");
  const doc = box(page, "files.document.docx");
  const program = box(page, "files.document.programs");
  assert.ok(await program.isDisabled());
  await tabTo(page, doc);
  await page.keyboard.press("Space");
  await tabTo(page, program);
  await page.keyboard.press("Space");
  await snapshot(page, "forced-program");
  await doc.uncheck();
  await toggle.click();
  const search = page.getByRole("searchbox");
  await search.fill("Mail.Send");
  assert.ok(!await program.isVisible());
  await page.locator(allow).click();
  assert.equal(await search.inputValue(), "");
  assert.equal(await toggle.getAttribute("aria-expanded"), "true");
  assert.equal(await program.getAttribute("aria-invalid"), "true");
  assert.ok(await program.evaluate(el => {
    const { x, y, width, height } = el.getBoundingClientRect();
    return el === document.activeElement && el === document.elementFromPoint(x + width / 2, y + height / 2);
  }));
  await snapshot(page, "forced-correction");
  await program.uncheck();
  await page.locator(allow).click();
  const text = await page.locator("main").innerText();
  assert.match(text, /Get drive item/);
  assert.doesNotMatch(text, /Read Word document|Run JavaScript|Read text range/);
  await snapshot(page, "forced-review");
});

test("Static catalog approval and reconnection preserve only the confirmed choices", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page, connected, reconnect } = await start(t, browser, { viewport: phone });
  const group = await openGroup(page, "files");
  await openGroup(page, "mail");
  const initial = ["files.drives.list", "files.drive.root.children.list", "files.document.docx",
    "files.document.programs", "mail.send"];
  for (const id of initial) await box(page, id).check();
  await page.locator(allow).click();
  await page.locator(allow).click();
  const first = await connected();
  assert.deepEqual(first.rights.sort(), initial.sort());
  const allowed = grant => [...release.allowedPrograms({ rights: rights.filter(r => grant.rights.includes(r.id)) })];
  assert.deepEqual(allowed(first), ["files.document.docx"]);

  await reconnect();
  await page.locator(allow).click();
  assert.deepEqual(await selected(page), initial);
  assert.ok(await group.locator('input[value="files.document.docx"]').isVisible());
  await box(page, "files.document.pptx").check();
  await box(page, "files.document.docx").uncheck();
  await box(page, "mail.send").uncheck();
  await snapshot(page, "replacement", box(page, "files.document.docx"));
  await page.locator(allow).click();
  const diff = await page.locator("main").innerText();
  assert.match(diff, /Remove immediately/);
  assert.match(diff, /Add when the connection completes/);
  const changed = key => page.locator('[data-review="' + key + '"] .permissions > li:visible > strong').allTextContents();
  // With no common document read, JavaScript access lapses immediately and must be granted anew.
  const script = label("files.document.programs", "en-US");
  assert.deepEqual((await changed("remove")).sort(), ["Read Word document", script, "Send new message"]);
  assert.deepEqual((await changed("add")).sort(), ["Read PowerPoint slides", script]);
  assert.match(diff, /Some actions appear twice/);
  const removed = page.locator('[data-review="remove"] .coverage li');
  assert.deepEqual(await removed.allTextContents(), ["Read Word document"]);
  assert.deepEqual(await page.locator('[data-review="add"] .coverage li').allTextContents(), ["Read PowerPoint slides"]);
  await snapshot(page, "replacement-review");
  await snapshot(page, "replacement-program", removed);
  await snapshot(page, "replacement-confirm", page.locator(allow));
  await page.getByRole("button", { name: "Remove and continue" }).click();
  const next = await connected();
  assert.equal(next.lineage, first.lineage);
  assert.notEqual(next.rev, first.rev);
  assert.deepEqual(allowed(next), ["files.document.pptx"]);
  assert.deepEqual(next.rights.sort(), ["files.document.pptx", "files.document.programs",
    "files.drive.root.children.list", "files.drives.list"]);
});

test("Changes to retained program access are visible without expanding unchanged choices", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const prior = ["files.drives.list", "files.drive.root.children.list", "files.document.docx",
    "files.document.xlsx", "files.document.programs"];
  const { page } = await start(t, browser, { prior, viewport: phone, colorScheme: "dark" });
  await box(page, "files.document.pptx").check();
  await box(page, "files.document.docx").uncheck();
  await page.locator(allow).click();
  const kept = page.locator('[data-review="keep"]');
  assert.equal(await kept.locator("details[open]").count(), 0);
  const coverage = kept.locator(".coverage:visible");
  assert.equal(await coverage.count(), 2);
  assert.match(await coverage.first().innerText(), /JavaScript will lose access to[\s\S]*Read Word document/);
  assert.match(await coverage.last().innerText(), /JavaScript can use[\s\S]*Read PowerPoint slides.*New/);
  assert.ok((await coverage.last().innerText()).includes("Read saved Excel values"));
  await snapshot(page, "retained-program", coverage.first());
  await snapshot(page, "retained-confirm", page.locator(allow));
});

test("A full grant can be inspected, renewed intact and then revoked by service group", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  for (const [size, viewport] of [["desktop", desktop], ["phone", narrow]]) {
    await t.test(size, async t => {
      const { page, connected, reconnect, disconnected } = await start(t, browser, { viewport, prior: ids });
      assert.deepEqual(await selected(page), ids);
      assert.equal(await page.locator('input[aria-invalid="true"]').count(), 0);
      await measure(t, page, size + " all selected");
      await snapshot(page, size + "-all-selected");
      assert.equal(await page.locator('[data-expand][aria-expanded="true"]').count(), 0);
      const excel = page.locator('[data-workload="excel"]');
      const excelCount = ids.filter(id => id.startsWith("excel.")).length;
      assert.ok((await excel.innerText()).includes("Selected " + excelCount));
      assert.ok((await excel.innerText()).length < 200);
      await openGroup(page, "excel");
      assert.equal(await excel.locator(".pick-series[open]").count(), 0);
      const search = page.getByRole("searchbox");
      await search.fill("excel.functions.abs");
      const calc = box(page, "excel.functions.abs");
      assert.ok(await calc.isVisible());
      await search.press("Escape");
      assert.ok(await calc.isHidden());
      await excel.locator("[data-expand]").click();
      assert.deepEqual(await selected(page), ids);
      await page.locator(allow).click();
      const kept = page.locator('[data-review="keep"]');
      assert.equal(await kept.locator(".permissions > li").count(), ids.length);
      const summaries = kept.locator("details.service-group > summary");
      assert.equal(await summaries.count(), 10);
      assert.equal(await kept.locator("details[open]").count(), 0);
      await measure(t, page, size + " all selected review");
      await snapshot(page, size + "-all-review");
      await tabTo(page, summaries.first());
      await page.keyboard.press("Enter");
      assert.ok(await kept.locator(".permissions > li:visible").count() > 0);
      await snapshot(page, size + "-all-inspect", summaries.first());
      await page.keyboard.press("Enter");
      await tabTo(page, page.locator(allow));
      await snapshot(page, size + "-all-confirm");
      await page.keyboard.press("Enter");
      await page.getByText("Connected", { exact: true }).waitFor();
      assert.deepEqual((await connected()).rights.sort(), ids);

      await reconnect();
      await page.locator(allow).click();
      for (const group of await page.locator("[data-workload]").all()) {
        await group.locator('[data-preset="off"], [data-clear-group]').click();
      }
      assert.deepEqual(await selected(page), []);
      await page.locator(allow).click();
      const removal = page.locator('[data-review="remove"]');
      assert.equal(await removal.locator(".permissions > li").count(), ids.length);
      assert.equal(await removal.locator("details.service-group:not([open])").count(), 10);
      await measure(t, page, size + " full revocation");
      await snapshot(page, size + "-all-revoke");
      const revoke = page.getByRole("button", { name: "Revoke access", exact: true });
      await tabTo(page, revoke);
      await revoke.press("Enter");
      await page.getByRole("link", { name: "Return to Codex" }).waitFor();
      assert.equal(await page.locator(".permissions > li").count(), ids.length);
      await snapshot(page, size + "-all-receipt");
      await disconnected();
    });
  }
});

test("Large grant edits reopen changed topics and reveal invalid choices at double text size", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page } = await start(t, browser, { prior: ids, viewport: narrow, fontSize: 32 });
  await page.emulateMedia({ forcedColors: "active" });
  const excel = page.locator('[data-workload="excel"]');
  const search = page.getByRole("searchbox");
  const calc = box(page, "excel.functions.abs");
  await snapshot(page, "compact-forced", excel.locator("[data-expand]"));
  await search.fill("excel.functions.abs");
  await calc.uncheck();
  await search.press("Escape");
  assert.match(await excel.innerText(), /Removed 1/);
  await page.locator(allow).click();
  await page.locator('[value="edit"]').click();
  assert.ok(await calc.isVisible());
  assert.ok(!await calc.isChecked());
  assert.equal(await page.locator('[data-expand][aria-expanded="true"]').count(), 1);
  assert.equal(await excel.locator("details[open]").count(), 1);
  await calc.check();
  await excel.locator("[data-expand]").click();
  await page.locator('[data-workload="files"] [data-preset="off"]').click();
  assert.match(await excel.innerText(), /Select the required actions/);
  await search.fill("mail.send");
  await page.locator(allow).click();
  assert.equal(await search.inputValue(), "");
  const invalid = page.locator('input[aria-invalid="true"]:focus');
  assert.ok(await invalid.isVisible());
  await snapshot(page, "compact-invalid", invalid);
});

test("Removing a prerequisite reopens the affected calculation and identifies its scope", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page } = await start(t, browser, { viewport: phone });
  const excel = await openGroup(page, "excel");
  const calc = box(page, "excel.functions.abs");
  const summary = excel.locator("details").filter({ has: box(page, "excel.functions.abs") }).locator("summary");
  assert.ok(await calc.isDisabled());
  const jump = excel.getByRole("button", { name: "Go to Files" });
  await snapshot(page, "excel-jump", jump);
  await jump.click();
  const drives = box(page, "files.drives.list");
  assert.ok(await drives.evaluate(el => el === document.activeElement));
  assert.deepEqual(await selected(page), []);
  await page.keyboard.press("Space");
  await snapshot(page, "excel-source", drives);
  const source = box(page, "files.drive.root.children.list");
  await source.check();
  await summary.click();
  await calc.check();
  await summary.click();
  assert.match(await summary.innerText(), /Selected 1/);
  await snapshot(page, "excel-series", summary);
  await excel.locator("[data-expand]").click();
  await source.uncheck();
  await page.locator(allow).click();
  assert.ok(await calc.isVisible());
  assert.ok(await calc.evaluate(el => el === document.activeElement));
  await snapshot(page, "excel-correction");
  await source.check();
  await page.locator(allow).click();
  const text = await page.locator("main").innerText();
  assert.equal(await page.locator(".permissions > li").count(), 3);
  assert.match(text, /Files\.ReadWrite/);
  assert.match(text, /temporary session (?:without saving changes|that never saves)/);
  await snapshot(page, "excel-review", page.getByText("Calculate abs", { exact: true }));
});

test("A transcript listing with scripting disabled excludes transcript content", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page } = await start(t, browser, { viewport: phone, javaScriptEnabled: false, colorScheme: "dark" });
  assert.equal(await page.getByRole("searchbox").count(), 0);
  assert.ok(await box(page, "meetings.transcripts.content").isVisible());
  await box(page, "meetings.transcripts.list").check();
  await page.locator(allow).click();
  assert.ok(await page.getByRole("alert").isVisible());
  assert.deepEqual(await selected(page), ["meetings.transcripts.list"]);
  await snapshot(page, "no-js-missing");
  await box(page, "meetings.online.find").check();
  await snapshot(page, "no-js-transcript", box(page, "meetings.transcripts.content"));
  await page.locator(allow).click();
  const text = await page.locator("main").innerText();
  assert.match(text, /Transcript text is not included/);
  assert.doesNotMatch(text, /Read meeting transcript text|Run JavaScript/);
  await snapshot(page, "no-js-review");
});

test("Delegated Inbox, directory lookup, sending and programs are independent choices", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page, connected } = await start(t, browser, { viewport: phone, colorScheme: "dark" });
  const mail = await openGroup(page, "mail");
  await mail.locator('[data-preset="read"]').click();
  assert.ok(!(await selected(page)).some(id => id.startsWith("mail.shared.") || id.endsWith(".programs") || id === "mail.send"));
  await mail.locator('[data-preset="off"]').click();
  const lookup = box(page, "mail.shared.lookup");
  const delegated = mail.locator("details").filter({ has: lookup }).locator("summary");
  await snapshot(page, "delegated-collapsed", delegated);
  await delegated.click();
  const inbox = box(page, "mail.shared.inbox");
  assert.ok(await inbox.isDisabled());
  await lookup.check();
  assert.ok(!await inbox.isDisabled());
  assert.deepEqual(await selected(page), ["mail.shared.lookup"]);
  await snapshot(page, "delegated-lookup", lookup);
  await inbox.check();
  await box(page, "mail.shared.messages").check();
  await snapshot(page, "delegated-messages", inbox);
  for (const id of ["mail.send", "mail.read", "mail.programs"]) await box(page, id).check();
  const approved = ["mail.programs", "mail.read", "mail.send", "mail.shared.inbox", "mail.shared.lookup", "mail.shared.messages"];
  assert.deepEqual(await selected(page), approved);
  await page.locator(allow).click();
  const text = await page.locator("main").innerText();
  for (const scope of ["Mail.Read.Shared", "User.Read.All", "Mail.Send"]) assert.ok(text.includes(scope));
  assert.deepEqual(await page.locator(".coverage li").allTextContents(), ["Read mail"]);
  assert.doesNotMatch(text, /Check a delegated Inbox message/);
  await snapshot(page, "delegated-review");
  await snapshot(page, "delegated-program", page.locator(".coverage li"));
  await snapshot(page, "delegated-review-inbox", page.getByText("Check a delegated Inbox", { exact: true }));
  await snapshot(page, "delegated-confirm", page.locator(allow));
  await page.locator(allow).click();
  const grant = await connected();
  assert.deepEqual(grant.rights.sort(), approved);
  const allowed = release.allowedPrograms({ rights: rights.filter(r => grant.rights.includes(r.id)) });
  assert.ok(allowed.has("mail.search"));
  assert.ok(![...allowed].some(op => op.startsWith("mail.shared.") || op === "mail.send"));
});

async function checkHeader(t, page) {
  const sizing = await page.locator("header select").evaluate(select => {
    const styles = getComputedStyle(select);
    const canvas = document.createElement("canvas").getContext("2d");
    canvas.font = styles.font;
    const longest = Math.ceil(Math.max(...Array.from(select.options, option => canvas.measureText(option.text).width)));
    const space = select.clientWidth - parseFloat(styles.paddingLeft) - parseFloat(styles.paddingRight);
    const text = document.createTreeWalker(select.closest("header"), NodeFilter.SHOW_TEXT);
    while (text.nextNode() && !text.currentNode.textContent.includes("Productivity Connector")) { /* find the product */ }
    const title = text.currentNode;
    const split = ["Productivity", "Connector"].filter(word => {
      const range = document.createRange();
      const start = title.textContent.indexOf(word);
      range.setStart(title, start);
      range.setEnd(title, start + word.length);
      return new Set([...range.getClientRects()].map(r => r.top)).size !== 1;
    });
    return { longest, space, split };
  });
  t.diagnostic("Theme control " + sizing.space + " CSS px after padding, widest label " + sizing.longest + " CSS px");
  assert.ok(sizing.space >= sizing.longest + 12, "Theme label needs room for the dropdown arrow");
  assert.deepEqual(sizing.split, [], "Keep the product name readable at increased font sizes");
}

test("Connection check identifies the client, reviews explicit changes and revokes only that connection", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const root = ["text", "docx", "pptx"].flatMap(format =>
    ["create", "replace"].map(verb => "files." + format + "." + verb + "InRoot"));
  const workbook = ["excel.comments.create", "excel.worksheets.add"];
  const producers = ["files.drives.list", "files.drive.root.children.list", "files.drive.root.get", "files.drive.item.get",
    "files.textRange", "files.document.docx", "files.document.pptx", "excel.worksheets.list"];
  const exact = [...producers, ...root, ...workbook].sort();
  const notices = {
    "en-US": [/local client.*up to two hours/, /Renewal cannot extend the two-hour limit/, "Clear Excel selections"],
    "es-ES": [/cliente local.*máximo de dos horas/, /renovación no amplía el límite de dos horas/, "Borrar selección de Excel"],
    "ja-JP": [/ローカルクライアント.*最長 2 時間/, /更新しても最長 2 時間の制限は延長されません/, "Excel の選択をすべて解除"],
  };
  for (const [locale, viewport, colorScheme, fontSize, version, revoke, receipt, back] of [
    ["en-US", desktop, "light", 16, /no version condition/, "Revoke access", "Connection revoked", "Return to Connection check"],
    ["es-ES", phone, "dark", 20, /sin condición de versión/, "Revocar acceso", "Conexión revocada", "Volver a Connection check"],
    ["ja-JP", narrow, "light", 32, /バージョンの条件を付けません/, "アクセス権を取り消す", "接続を取り消しました", "Connection check に戻る"],
  ]) {
    await t.test(locale, async t => {
      const organization = "Équipe de Montréal";
      const { page, connected, reconnect, disconnected, f } = await picker(t, browser, {
        rights, viewport, locale, colorScheme, fontSize, connectionCheck: true, exchange: true, organization: "  " + organization + "  ",
      });
      const tag = locale.slice(0, 2) + "-check-";
      async function identify() {
        const text = await page.locator("main").textContent();
        assert.match(text, /Connection check/);
        assert.doesNotMatch(text, /Codex/);
        assert.equal(await page.evaluate(() => getComputedStyle(document.documentElement).fontSize), fontSize + "px");
      }
      await identify();
      await checkAppearance(page, colorScheme === "dark");
      const [notice, limit, clear] = notices[locale];
      assert.match(await page.locator("p.warning").innerText(), notice);
      await snapshot(page, tag + "start");
      await checkHeader(t, page);
      await tabTo(page, page.locator(allow));
      await page.locator(allow).press("Enter");
      await page.locator("[data-workload]").first().waitFor();
      await identify();
      assert.equal(await page.locator(".account").getByText(organization, { exact: true }).textContent(), organization);
      assert.deepEqual(await selected(page), []);
      const files = await openGroup(page, "files");
      const excel = await openGroup(page, "excel");
      for (const group of [files, excel]) {
        for (const preset of await group.locator('[data-preset="read"], [data-preset="write"]').all()) {
          await preset.click();
          assert.ok((await selected(page)).every(id => !root.includes(id) && !workbook.includes(id)));
          await group.locator('[data-preset="off"]').click();
        }
      }
      for (const id of [...producers, ...root, ...workbook]) {
        const choice = box(page, id);
        if (!await choice.isVisible()) {
          const group = page.locator("details:not([open])").filter({ has: choice });
          await group.locator("summary").click();
        }
        await choice.check();
      }
      assert.deepEqual(await selected(page), exact);
      await snapshot(page, tag + "workbook", box(page, workbook[0]));
      await page.locator(allow).click();
      await identify();
      const choices = page.locator('[data-review="selected"] .permissions > li:visible > strong');
      assert.deepEqual((await choices.allTextContents()).sort(), exact.map(id => label(id, locale)).sort());
      assert.match(await page.locator("main").innerText(), version);
      const renewal = page.getByText(limit);
      assert.ok(await renewal.isVisible());
      await snapshot(page, tag + "limit", renewal);
      await measure(t, page, locale + " 16-choice review");
      await snapshot(page, tag + "review", choices.filter({ hasText: label(workbook[0], locale) }));
      await tabTo(page, page.locator(allow));
      await snapshot(page, tag + "confirm");
      await page.locator(allow).press("Enter");
      await page.getByText("Connected", { exact: true }).waitFor();
      assert.deepEqual((await connected()).rights.sort(), exact);
      const other = await f.connect(["mail.read"]);
      await reconnect();
      await page.locator(allow).click();
      assert.deepEqual(await selected(page), exact);
      const clearExcel = excel.getByRole("button", { name: clear, exact: true });
      assert.ok(await clearExcel.isEnabled());
      const search = page.getByRole("searchbox");
      await search.fill("Files.ReadWrite");
      assert.ok(await box(page, workbook[0]).isVisible());
      assert.ok(!await clearExcel.isVisible());
      await search.press("Escape");
      await excel.locator("[data-expand]").focus();
      await tabTo(page, clearExcel);
      await snapshot(page, tag + "clear");
      await page.keyboard.press("Space");
      assert.ok(await clearExcel.isDisabled());
      assert.ok(await clearExcel.evaluate(el => el === document.activeElement));
      const remaining = exact.filter(id => id.startsWith("files."));
      assert.deepEqual(await selected(page), remaining);
      const tally = page.locator("[data-tally]");
      assert.equal(await tally.getAttribute("role"), "status");
      assert.equal(await tally.getAttribute("aria-atomic"), "true");
      assert.match(await tally.innerText(), /Excel.*13/s);
      await snapshot(page, tag + "tally", tally);
      await files.locator('[data-preset="off"]').click();
      assert.deepEqual(await selected(page), []);
      await page.locator(allow).click();
      await identify();
      const remove = page.getByRole("button", { name: revoke, exact: true });
      const removed = page.locator('[data-review="remove"]');
      assert.equal(await removed.locator(".permissions > li").count(), exact.length);
      assert.equal(await removed.locator("details.service-group:not([open])").count(), 2);
      await snapshot(page, tag + "summary", removed);
      await tabTo(page, remove);
      await snapshot(page, tag + "revoke");
      await remove.press("Enter");
      const link = page.getByRole("link", { name: back, exact: true });
      await link.waitFor();
      await identify();
      assert.ok(await page.getByRole("heading", { name: receipt }).isVisible());
      await snapshot(page, tag + "receipt");
      assert.ok(await link.evaluate(el => !!(el.compareDocumentPosition(document.querySelector("main ul")) &
        Node.DOCUMENT_POSITION_FOLLOWING)));
      await snapshot(page, tag + "return", link);
      await disconnected();
      assert.equal((await f.call(other.access_token)).status, 200);
      await link.click();
      assert.equal(await page.locator("body").innerText(), "Canceled");
    });
  }
});
