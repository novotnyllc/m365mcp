import assert from "node:assert/strict";
import { test } from "node:test";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/excel.ts";
import { exampleDriveId as drive } from "@m365mcp/graph/src/drive-example.ts";
import { documentMime } from "@m365mcp/graph/src/documents.ts";
import { listWorksheets } from "@m365mcp/graph/src/reads/excel.ts";
import { listDrives, rootChildren } from "@m365mcp/graph/src/reads/files.ts";
import { extraChanges } from "@m365mcp/graph/src/registry.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const [change] = changes;
const op = "excel.comments.create";
const readers = [listDrives, rootChildren, listWorksheets];

async function fixture(t, add = false) {
  const selected = approvedChange(add ? changes[1] : change);
  const needed = add ? [listDrives, rootChildren] : readers;
  const state = setup(t, needed, [selected]);
  const { f, connect } = state;
  const account = await connect([...needed.map(r => r.right.id), selected.change.right.id]);
  const item = { id: "01BOOK", name: "Budget.xlsx", size: 128, file: { mimeType: documentMime.xlsx },
    parentReference: { driveId: drive, id: "01ROOT", path: "/drive/root:" }, eTag: '"v1"', cTag: '"c1"',
    sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
      webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" } };
  const sheet = { id: "{FC034FA8-F8CC-4D24-9C0A-02A81B7792A0}", name: "Summary", visibility: "Visible" };
  f.graph = () => Response.json({ value: [{ id: drive, name: "Work", driveType: "business", owner: { user: { id: oid } } }] });
  const driveId = (await account.read(listDrives.right.id)).items[0].id;
  f.graph = () => Response.json({ value: [item] });
  const driveItemId = (await account.read(rootChildren.right.id, { driveId })).items[0].id;
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/createSession")) return Response.json({ id: "session", persistChanges: false }, { status: 201 });
    if (path.endsWith("/closeSession")) return new Response(null, { status: 204 });
    if (path.endsWith("/worksheets")) return Response.json({ value: [{ ...sheet, position: 0 }] });
    return Response.json(item);
  };
  if (add) return { ...state, selected, item, sheet, account,
    request: { op: selected.change.operation.op, args: { driveId, driveItemId, name: "Forecast" } } };
  const worksheetId = (await account.read(listWorksheets.right.id, { driveId, driveItemId })).items[0].id;
  const args = { driveId, driveItemId, worksheetId, address: "B7", content: "Please check these totals." };
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (request.method !== "GET") throw Error("lost response");
    if (path.includes("/range(")) return Response.json({ address: sheet.name + "!B7", rowCount: 1, columnCount: 1, cellCount: 1 });
    return Response.json(path.includes("/worksheets/") ? sheet : item);
  };
  return { ...state, selected, item, sheet, account, request: { op, args } };
}

test("only the reviewed Excel comment can use these approval labels and remains outside the release", () => {
  assert.equal(change.operation.op, op);
  assert.ok(!extraChanges.some(c => c.operation.op === op));
  assert.equal(approvedChange(change).scope, "shared");
  assert.throws(() => approvedChange({ ...change }), /Unreviewed/);
});

for (const [lang, fields, impact, recovery] of [
  ["en", /Workbook folder.*Workbook ID.*Current version.*Worksheet.*Target cell.*Comment to post/,
    /current and future.*notify.*rename or replacement.*redirect.*no undo/, /workbook and cell.*Do not retry.*fresh approval/],
  ["es", /Carpeta del libro.*Id. del libro.*Versión actual.*Hoja de cálculo.*Celda de destino.*Comentario que se publicará/,
    /ahora o en el futuro.*notificaciones.*nombre.*reemplaza.*otra hoja.*deshacer/, /libro y la celda.*incierto.*aprobación/],
  ["ja", /ブックのフォルダー.*ブック ID.*現在のバージョン.*ワークシート.*投稿先のセル.*投稿するコメント/,
    /現在または今後.*通知.*シート名.*入れ替え.*別のシート.*取り消せません/, /ブックとセル.*再投稿しない.*承認/],
]) {
  test("Excel " + lang + " shows the exact post and an uncertain receipt blocks replay after restart", async t => {
    const { selected, f, preview, row, restart, calls, account, request } = await fixture(t);
    const pending = await account.propose(request);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, fields);
    assert.match(html, impact);
    assert.match(html, /Budget\.xlsx.*01BOOK.*Summary.*Summary!B7.*Please check these totals\./);
    assert.ok(html.includes(selected.submitLabel[lang]));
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
    assert.ok(!extraChanges.some(c => c.operation.op === request.op));
    assert.equal(selected.scope, "shared");
    const pending = await account.propose(request);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, impact);
    assert.match(html, /Budget\.xlsx.*01BOOK.*Forecast/);
    assert.ok(html.includes(selected.submitLabel[lang]));
    assert.doesNotMatch(html, /Summary|ref_|workbook\/worksheets|@odata/);
    const added = { ...sheet, id: "{00000000-0000-4000-8000-000000000001}", name: "Forecast", position: 1 };
    const value = [{ ...sheet, position: 0 }];
    f.graph = wire => {
      if (wire.method === "POST") {
        value.push(added);
        return Response.json(added, { status: 201 });
      }
      return Response.json(new URL(wire.url).pathname.endsWith("/worksheets") ? { value } : item);
    };
    await f.consent(page, [], "allow", { "Accept-Language": lang, Accept: "text/html" });
    assert.equal((await account.status(pending.intentId)).status, "Completed");
    const writes = calls.filter(r => r.method === "POST");
    assert.equal(writes.length, 1);
    assert.deepEqual(await writes[0].json(), { name: "Forecast" });
  });
}
