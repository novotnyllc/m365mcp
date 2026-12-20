import assert from "node:assert/strict";
import test from "node:test";
import { issuer } from "@m365mcp/broker/test/flow.mjs";
import { homeChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { serverInfo } from "../../apps/m365/src/mcp.ts";
import { startSummary, subtitle } from "../../apps/m365/src/consent.ts";
import { rootFixture } from "../../apps/m365/test/approval-documents-fixture.mjs";
import { excelFixture, saveWorksheet } from "../../apps/m365/test/approval-excel-fixture.mjs";
import { capture, intercept, launch, signInButton, tabTo } from "./browser-driver.mjs";
import { desktop, narrow, phone } from "./browser-picker-fixture.mjs";

const modes = [
  ["en", desktop, "light", "Completed", "Unknown", /workbook and cell.*Do not retry/s],
  ["es", phone, "dark", "Completado", "Resultado desconocido", /libro y la celda.*incierto/s],
  ["ja", narrow, "light", "完了", "結果不明", /ブックとセル.*再投稿しない/s],
];

async function confirm(t, browser, state, mode, action) {
  const { f, account, request, selected } = state;
  const [locale, viewport, colorScheme, completed, unknown, recovery] = mode;
  const page = await browser.newPage({ viewport, colorScheme, locale, isMobile: viewport.width < 500 });
  t.after(() => page.close());
  page.setDefaultTimeout(4000);
  Object.assign(f.options, { name: serverInfo.title, subtitle, startSummary });
  const { approvalUrl, intentId } = await account.propose(request);
  await intercept(page, async (url, { method, headers, postData }) => {
    if (url.origin === "https://login.microsoftonline.com") {
      return new Response(null, { status: 303, headers: {
        location: f.upstream.callback(url.href, { name: "Alex Morgan", email: "alex@example.test" }),
      } });
    }
    assert.equal(url.origin, issuer);
    return f.broker.fetch(new Request(url, { method, headers, body: postData }));
  });
  assert.equal((await page.goto(approvalUrl)).status(), 200);
  const signIn = await signInButton(page, locale);
  assert.ok((await page.locator("main").innerText()).includes("Codex"));
  await signIn.click();
  const content = await page.locator("main").innerText();
  assert.ok(content.includes(serverInfo.title));
  assert.doesNotMatch(content, /ref_|downloadUrl|root-opaque|item-opaque/);
  const button = page.getByRole("button", { name: selected.submitLabel[locale], exact: true });
  assert.ok(await button.isVisible(), selected.submitLabel[locale]);
  const warning = await button.evaluate(node => document.getElementById(node.getAttribute("aria-describedby"))?.innerText);
  assert.equal(warning, (locale === "en" ? selected.change.guidance : selected.translations[locale]).consequence);
  const comment = action === "comment";
  if (action === "worksheet" || comment) {
    assert.ok(content.includes("Budget.xlsx"));
    if (comment) assert.match(content, /Summary!B7.*Please check these totals\./s);
    else {
      assert.ok(content.includes("Forecast") && !content.includes("Summary"));
      saveWorksheet(state);
    }
  } else {
    assert.ok(content.includes(state.name) && content.includes("SHA-256"));
    assert.ok(await page.getByText("/", { exact: true }).isVisible());
  }
  await tabTo(page, button);
  const snapshot = name => capture(page, locale + "-" + action + "-" + name, { viewportOnly: true });
  await snapshot("confirm");
  await page.keyboard.press("Enter");
  await page.locator("body[data-stage=outcome]").waitFor();
  const outcome = await page.locator("main").innerText();
  assert.ok(outcome.includes(comment ? unknown : completed), action);
  if (comment) assert.match(outcome, recovery);
  assert.equal((await account.status(intentId)).status, comment ? "Unknown" : "Completed");
  await snapshot("outcome");
}

test("Review business OneDrive and workbook actions with the keyboard", async t => {
  const browser = await launch();
  t.after(() => browser.close());
  for (const mode of modes) {
    for (const change of homeChanges) {
      const { op } = change.operation;
      await t.test(mode[0] + " " + op, async t => {
        const state = await rootFixture(t, change);
        await confirm(t, browser, state, mode, op);
        assert.equal(state.calls.filter(r => r.method === "PUT").length, 1);
      });
    }
    for (const action of ["comment", "worksheet"]) {
      await t.test(mode[0] + " " + action, async t => {
        const state = await excelFixture(t, action === "worksheet");
        await confirm(t, browser, state, mode, action);
        const path = action === "worksheet" ? "/worksheets/add" : "/comments";
        assert.equal(state.calls.filter(r => r.method === "POST" && new URL(r.url).pathname.endsWith(path)).length, 1);
      });
    }
  }
});
