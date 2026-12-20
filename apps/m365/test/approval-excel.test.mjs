import assert from "node:assert/strict";
import { test } from "node:test";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { rootChildren } from "@m365mcp/graph/src/reads/files.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { cursors } from "../src/cursors.ts";
import { release } from "../src/release-selection.ts";
import { exampleDriveId } from "@m365mcp/graph/src/drive-example.ts";
import { changes } from "@m365mcp/graph/src/changes/excel.ts";
import { extraChanges } from "@m365mcp/graph/src/registry.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { excelFixture as fixture, saveWorksheet } from "./approval-excel-fixture.mjs";

const [change] = changes;
const op = "excel.comments.create";

test("only the reviewed Excel comment can use these approval labels", () => {
  assert.equal(change.operation.op, op);
  assert.equal(extraChanges.find(c => c.operation.op === op), change);
  assert.equal(approvedChange(change).scope, "shared");
  assert.throws(() => approvedChange({ ...change }), /Unreviewed/);
});

for (const [lang, fields, impact, recovery] of [
  ["en", /Workbook folder.*Version fingerprint.*Worksheet.*Target cell.*Comment to post/,
    /current and future.*notify.*rename or replacement.*redirect.*no undo/, /workbook and cell.*Do not retry.*fresh approval/],
  ["es", /Carpeta del libro.*Huella de la versión.*Hoja de cálculo.*Celda de destino.*Comentario que se publicará/,
    /ahora o en el futuro.*notificaciones.*nombre.*reemplaza.*otra hoja.*deshacer/, /libro y la celda.*incierto.*aprobación/],
  ["ja", /ブックのフォルダー.*バージョンの識別用ハッシュ.*ワークシート.*投稿先のセル.*投稿するコメント/,
    /現在または今後.*通知.*シート名.*入れ替え.*別のシート.*取り消せません/, /ブックとセル.*再投稿しない.*承認/],
]) {
  test("Excel " + lang + " shows the exact post and an uncertain receipt blocks replay after restart", async t => {
    const { selected, f, preview, row, restart, calls, account, request } = await fixture(t);
    const pending = await account.propose(request);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, fields);
    assert.match(html, impact);
    assert.match(html, /Budget\.xlsx.*Summary.*Summary!B7.*Please check these totals\./);
    assert.ok(html.includes(selected.submitLabel[lang]));
    assert.ok(!html.includes(exampleDriveId));
    assert.doesNotMatch(html, /01BOOK|01ROOT|FC034FA8|internal-version/);
    assert.doesNotMatch(html, /ref_|workbook\/comments|@odata/);
    const result = await f.consent(page, [], "allow", { "Accept-Language": lang, Accept: "text/html" });
    assert.match(await result.text(), recovery);
    restart();
    assert.equal(row(pending.intentId).unresolved, 1);
    assert.equal((await account.propose(request, pending.intentId)).status, "Unknown");
    const next = await preview(await account.propose(request), {}, lang);
    assert.match(await next.clone().text(), /required name="acknowledgment"/);
    assert.equal((await f.consent(next)).status, 400);
    const writes = calls.filter(r => r.url.endsWith("/workbook/comments"));
    assert.equal(writes.length, 1);
    assert.deepEqual(await writes[0].json(), { cellAddress: "Summary!B7", content: request.args.content, contentType: "plain" });
  });
}

test("a changed sheet or revoked connection prevents posting an approved Excel comment", async t => {
  const { f, preview, account, request, sheet, calls } = await fixture(t);
  const first = await preview(await account.propose(request));
  sheet.name = "Revised";
  assert.match(await (await f.consent(first)).text(), /Not sent.*workbook or sheet changed/);
  const second = await preview(await account.propose(request));
  await f.revoke(account.access);
  assert.equal((await f.consent(second)).status, 400);
  assert.ok(calls.every(call => !call.url.endsWith("/workbook/comments")));
});

for (const [lang, impact] of [
  ["en", /blank, visible worksheet.*recalculate.*automation.*final check.*no undo/],
  ["es", /vacía y visible.*fórmulas.*automatizaciones.*última comprobación.*deshacer/],
  ["ja", /空白のワークシート.*再計算.*自動処理.*最終確認後.*取り消せません/],
]) {
  test("Excel " + lang + " reviews a blank sheet independently of reading or commenting", async t => {
    const { selected, f, preview, calls, account, request, item, sheet } = await fixture(t, true);
    assert.equal(request.op, "excel.worksheets.add");
    assert.equal(extraChanges.find(c => c.operation.op === request.op), selected.change);
    assert.equal(selected.scope, "shared");
    const pending = await account.propose(request);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, impact);
    assert.match(html, /Budget\.xlsx.*Forecast/);
    assert.ok(html.includes(selected.submitLabel[lang]));
    assert.ok(!html.includes(exampleDriveId));
    assert.doesNotMatch(html, /01BOOK|01ROOT|FC034FA8|internal-version/);
    assert.doesNotMatch(html, /Summary|ref_|workbook\/worksheets|@odata/);
    saveWorksheet({ f, sheet, item });
    await f.consent(page, [], "allow", { "Accept-Language": lang, Accept: "text/html" });
    assert.equal((await account.status(pending.intentId)).status, "Completed");
    const writes = calls.filter(r => r.method === "POST");
    assert.equal(writes.length, 1);
    assert.deepEqual(await writes[0].json(), { name: "Forecast" });
  });
}

for (const add of [true, false]) {
  test("exact-name Excel " + (add ? "sheet" : "comment") + " approval works without a folder listing", async t => {
    const state = await fixture(t, add, true);
    const { preview, calls, account, request, f } = state;
    const pending = await account.propose(request);
    const page = await preview(pending);
    const html = await page.clone().text();
    assert.match(html, add ? /Budget\.xlsx.*Forecast/ : /Budget\.xlsx.*Summary!B7.*Please check these totals/);
    assert.ok(!html.includes(exampleDriveId));
    assert.doesNotMatch(html, /01BOOK|01ROOT|FC034FA8|internal-version|ref_/);
    if (add) saveWorksheet(state);
    await f.consent(page);
    assert.equal((await account.status(pending.intentId)).status, add ? "Completed" : "Unknown");
    assert(!calls.some(r => r.url.includes("/children")));
    assert.equal(calls.filter(r => r.url.includes("root:/Budget.xlsx")).length, 1);
    assert.equal(calls.filter(r => r.method === "POST" && r.url.endsWith(add ? "/worksheets/add" : "/comments")).length, 1);
  });
}

test("worksheet search still rejects an exact-name result when the grant also includes a listing", async t => {
  const { f, account, request, calls, sql, item, readWorkbook } = await fixture(t, false, true, [rootChildren]);
  const { driveId, driveItemId } = request.args;
  const op = "excel.worksheets.list";
  const { grant } = account;
  assert.ok(grant.rights.some(right => right.id === rootChildren.right.id));
  assert.ok(release.canRead(grant, op));
  const pages = cursors(sql, new Keyring(f.env, f.options.audience));
  const reader = new MailReader(g => pages.store(g, "mail"), sql, release.reads);
  const before = calls.length;
  const args = { query: "Summary", limit: 2, sources: [{ op, args: { driveId, driveItemId } }] };
  await assert.rejects(release.search(grant, reader, pages.store(grant, "search"), args), { code: "unavailable" });
  assert.equal(calls.length, before);

  // The same workbook, grant and search become valid with a listing-issued reference.
  f.graph = () => Response.json({ value: [item] });
  const listed = await account.read(rootChildren.right.id, { driveId });
  args.sources[0].args.driveItemId = listed.items[0].id;
  f.graph = readWorkbook;
  const result = await release.search(grant, reader, pages.store(grant, "search"), args);
  assert.deepEqual(result.items.map(i => [i.op, i.title]), [[op, "Summary"]]);
});
