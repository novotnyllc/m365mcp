import assert from "node:assert/strict";
import test from "node:test";
import { release } from "../../apps/m365/src/release-selection.ts";
import { programRight } from "../../apps/m365/src/program-policy.ts";
import { describeChoice } from "../../apps/m365/src/consent.ts";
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
  const height = await page.evaluate(() => document.documentElement.scrollHeight);
  t.diagnostic(name + " height " + height + " CSS px");
}

test("Full static selection and review across language and display preferences", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  t.diagnostic(release.rights.length + " rights plus " + programs.length + " optional programs");
  for (const [tag, viewport, locale, colorScheme] of [
    ["desktop", desktop, "en-US", "light"],
    ["phone", phone, "en-US", "dark"],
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
      const planner = box(page, "tasks.planner.programs");
      await snapshot(page, tag + "-planner", planner);
      const details = tasks.locator("details").filter({ hasText: label("tasks.planner.plans", locale) });
      await details.locator("summary").click();
      await snapshot(page, tag + "-planner-reads", details.locator("summary"));
      await tasks.locator("[data-expand]").click();
      for (const area of ["calendar", "files"]) await openGroup(page, area);
      for (const id of ["calendar.groups.list", "calendar.shared.calendars", "calendar.shared.programs",
        "files.drives.list", "files.drive.root.children.list", "files.document.docx"]) {
        await box(page, id).check();
      }
      await snapshot(page, tag + "-document", box(page, "files.document.docx"));
      const choices = await selected(page);
      assert.equal(choices.length, 7);
      await page.locator(allow).click();
      await measure(t, page, tag + " seven-choice review");
      const labels = await page.locator(".permissions li strong").allTextContents();
      assert.deepEqual(labels.sort(), rights.filter(r => choices.includes(r.id)).map(r => describeChoice(r, locale).label).sort());
      await snapshot(page, tag + "-review");
      await snapshot(page, tag + "-review-content", page.getByText(label("files.document.docx", locale), { exact: true }));
      await snapshot(page, tag + "-review-confirm", page.locator(allow));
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
  assert.match(diff, /Remove immediately[\s\S]*Send new message[\s\S]*Read Word document/);
  assert.match(diff, /Add when the connection completes[\s\S]*Read PowerPoint slides/);
  assert.match(diff, /Run JavaScript .*Read saved documents · Read PowerPoint slides/);
  await snapshot(page, "replacement-review");
  await snapshot(page, "replacement-confirm", page.locator(allow));
  await page.getByRole("button", { name: "Remove and continue" }).click();
  const next = await connected();
  assert.equal(next.lineage, first.lineage);
  assert.notEqual(next.rev, first.rev);
  assert.deepEqual(allowed(next), ["files.document.pptx"]);
  assert.deepEqual(next.rights.sort(), ["files.document.pptx", "files.document.programs",
    "files.drive.root.children.list", "files.drives.list"]);
});

test("The largest prior grant fits a real browser form and review", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  const { page, connected } = await start(t, browser, { viewport: desktop, prior: ids });
  assert.deepEqual(await selected(page), ids);
  assert.equal(await page.locator('input[aria-invalid="true"]').count(), 0);
  await measure(t, page, "all selected");
  await snapshot(page, "all-selected");
  await page.locator(allow).click();
  assert.equal(await page.locator(".permissions li").count(), ids.length);
  await measure(t, page, "all selected review");
  await snapshot(page, "all-review");
  await snapshot(page, "all-confirm", page.locator(allow));
  await page.locator(allow).click();
  assert.deepEqual((await connected()).rights.sort(), ids);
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
  assert.equal(await page.locator(".permissions li").count(), 3);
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
  assert.match(text, /JavaScript programs can read your mail/);
  assert.doesNotMatch(text, /Check a delegated Inbox message/);
  await snapshot(page, "delegated-review");
  await snapshot(page, "delegated-review-inbox", page.getByText("Check a delegated Inbox", { exact: true }));
  await snapshot(page, "delegated-confirm", page.locator(allow));
  await page.locator(allow).click();
  const grant = await connected();
  assert.deepEqual(grant.rights.sort(), approved);
  const allowed = release.allowedPrograms({ rights: rights.filter(r => grant.rights.includes(r.id)) });
  assert.ok(allowed.has("mail.search"));
  assert.ok(![...allowed].some(op => op.startsWith("mail.shared.") || op === "mail.send"));
});
