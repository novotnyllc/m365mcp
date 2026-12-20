import assert from "node:assert/strict";
import { test } from "node:test";
import { changes } from "@m365mcp/graph/src/changes/onenote.ts";
import { reads } from "@m365mcp/graph/src/reads/onenote.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

async function fixture(t) {
  const ops = ["onenote.notebooks", "onenote.notebookSections", "onenote.pages"];
  const selected = changes.map(approvedChange);
  assert.deepEqual(selected.filter(item => item.scope === "personal").map(item => item.change.right.id), ["onenote.createNotebook"]);
  const state = setup(t, reads.filter(read => ops.includes(read.right.id)), selected);
  const account = await state.connect([...ops, ...changes.map(c => c.right.id)]);
  const lastModifiedDateTime = "2026-04-21T03:00:00Z";
  const notebook = { id: "1-book", displayName: "Travel", userRole: "Owner", isShared: true, isDefault: false, lastModifiedDateTime };
  const section = { id: "1-section", displayName: "Plans", parentNotebook: notebook, lastModifiedDateTime, isDefault: false };
  const page = { id: "1-page", title: "Day trip", parentSection: section, parentNotebook: notebook, lastModifiedDateTime };
  async function reference(op, args, item) {
    state.f.graph = () => Response.json({ value: [item] });
    return (await account.read(op, args)).items[0].id;
  }
  const notebookId = await reference(ops[0], {}, notebook);
  const sectionId = await reference(ops[1], { notebookId }, section);
  const pageId = await reference(ops[2], { sectionId }, page);
  state.f.graph = request => {
    if (request.method !== "GET") throw Error("response lost");
    return Response.json(request.url.includes("/pages/") ? page : request.url.includes("/notebooks/") ? notebook : section);
  };
  const common = { notebookId, sectionId, text: "Bring <button>tea</button>" };
  return { ...state, account, notebook, notebookId,
    create: { op: "onenote.createPage", args: { ...common, title: "Picnic" } },
    append: { op: "onenote.appendPage", args: { ...common, pageId } } };
}

test("OneNote creation recovery requires destination inspection and fresh approval in every language", () => {
  for (const change of changes.filter(c => c.operation.op.startsWith("onenote.create"))) {
    assert.match(change.guidance.reconcile, /Check .*OneNote.*Do not retry while.*fresh approval/);
    assert.doesNotMatch(change.guidance.reconcile, /before trying again/);
    const { translations } = approvedChange(change);
    assert.match(translations.es.reconcile, /OneNote.*No .*incierto.*otra aprobación/);
    assert.match(translations.ja.reconcile, /OneNote.*不明.*改めて承認/);
  }
});

test("OneNote creation and append show the shared notebook hierarchy and stop on role loss", async t => {
  const { f, calls, create, append, account, notebook, preview, row } = await fixture(t);
  const one = await account.propose(create);
  const two = await account.propose(append);
  assert.equal(row(one.intentId).mailbox, row(two.intentId).mailbox);
  const html = await (await preview(one, {}, "es")).text();
  assert.match(html, /Bloc de notas de tu propiedad.*Travel.*Compartido con otras personas.*Sí.*Plans.*Picnic/);
  assert.match(html, /&lt;button&gt;tea&lt;\/button&gt;/);
  const current = await preview(two, {}, "ja");
  const detail = await current.clone().text();
  assert.match(detail, /自分が所有するノートブック.*Travel.*はい.*Plans.*Day trip.*最終更新日時/);
  assert.match(detail, /このページの末尾に段落を追加/);
  notebook.userRole = "Contributor";
  assert.match(await (await f.consent(current)).text(), /Not sent/);
  assert.ok(calls.every(r => r.method === "GET"));
});

for (const [lang, accepted, unknown] of [
  ["en", /Accepted.*Completion is unconfirmed.*end of the page.*Do not repeat/, /Unknown.*end of the page/],
  ["es", /Aceptado.*no se ha confirmado.*final de la página.*No repitas/, /Resultado desconocido.*final de la página/],
  ["ja", /受付済み.*完了は確認されていません.*ページ末尾.*繰り返さない/, /結果不明.*ページ末尾/],
]) {
  test("OneNote " + lang + " distinguishes an acknowledged append from an ambiguous response without replay", async t => {
    const { account, f, preview, append, restart, calls, row } = await fixture(t);
    const read = f.graph;
    let length = "0";
    f.graph = request => request.method === "GET" ? read(request)
      : new Response(null, { status: 204, headers: { "Content-Length": length } });
    const approve = async proposal => {
      const review = await preview(proposal, {}, lang);
      return (await f.consent(review, [], "allow", { "Accept-Language": lang, Accept: "text/html" })).text();
    };
    const first = await account.propose(append);
    const html = await approve(first);
    assert.match(html, accepted);
    assert.doesNotMatch(html, /Completed|Completado|Delivery is unconfirmed/);
    assert.equal(row(first.intentId).unresolved, 0);
    length = "8";
    const another = { ...append, args: { ...append.args, text: "Pack a map" } };
    const second = await account.propose(another);
    assert.match(await approve(second), unknown);
    restart();
    assert.equal(row(second.intentId).unresolved, 1);
    const count = calls.length;
    const receipt = await account.propose(append, first.intentId);
    assert.equal(receipt.status, "Accepted");
    assert.match(receipt.guidance, /Completion is unconfirmed.*end of the page/);
    assert.equal((await account.propose(another, second.intentId)).status, "Unknown");
    assert.equal(calls.length, count);
    const next = await preview(await account.propose(append), {}, lang);
    assert.match(await next.clone().text(), /required name="acknowledgment"/);
    assert.equal((await f.consent(next)).status, 400);
    assert.deepEqual(calls.filter(r => r.method !== "GET").map(r => r.method), ["PATCH", "PATCH"]);
  });
}

test("a lost append is never repeated and an independent creation requires reconciliation", async t => {
  const { account, f, preview, create, append, restart, calls } = await fixture(t);
  const proposal = await account.propose(append);
  assert.match(await (await f.consent(await preview(proposal))).text(), /Unknown.*end of the page/);
  restart();
  assert.equal((await account.propose(append, proposal.intentId)).status, "Unknown");
  const separate = await preview(await account.propose(create));
  assert.match(await separate.clone().text(), /required name="acknowledgment"/);
  assert.equal((await f.consent(separate)).status, 400);
  assert.deepEqual(calls.filter(r => r.method !== "GET").map(r => r.method), ["PATCH"]);
});

test("a notebook can only be created by name in the signed-in account's default location", async t => {
  const op = "onenote.createNotebook";
  const { connect, f, calls, preview, restart } = setup(t, [], changes.map(approvedChange));
  const account = await connect([op]);
  const args = { displayName: "Trip notes" };
  for (const extra of [{ isShared: true }, { userRole: "Owner" }, { notebookId: "1-other" }, { destination: "/groups" }]) {
    await assert.rejects(account.propose({ op, args: { ...args, ...extra } }), /invalid_arguments/);
  }
  await assert.rejects(account.propose({ op: "onenote.createSection", args }), /unavailable/);
  const proposal = await account.propose({ op, args });
  for (const lang of ["es", "ja", "en"]) {
    const page = await preview(await account.propose({ op, args }, proposal.intentId), {}, lang);
    const html = await page.clone().text();
    assert.match(html, /&lt;signed&gt;/);
    assert.match(html, /\/me\/onenote\/notebooks/);
    assert.match(html, /Trip notes/);
    assert.ok(html.includes({ en: "does not change sharing", es: "No se cambiarán los permisos", ja: "共有設定は変更しません" }[lang]));
    assert.ok(html.includes({ en: "default OneNote location", es: "ubicación predeterminada", ja: "既定の保存先" }[lang]));
    if (lang === "en") {
      assert.equal(calls.length, 0);
      f.graph = () => Response.json({ ...args, id: "1-book", userRole: "Owner", isShared: true }, { status: 201 });
      assert.match(await (await f.consent(page)).text(), /Unknown.*OneNote/);
    }
  }
  restart();
  assert.equal((await account.propose({ op, args }, proposal.intentId)).status, "Unknown");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].url, "https://graph.microsoft.com/v1.0/me/onenote/notebooks");
  assert.deepEqual(await calls[0].json(), args);
});

for (const op of ["onenote.createSection", "onenote.createSectionGroup"]) {
  test(op + " identifies the shared target and rejects changes in ownership or visibility", async t => {
    const { f, calls, preview, account, notebookId, notebook } = await fixture(t);
    const args = { notebookId, displayName: "Ideas" };
    for (const lang of ["es", "ja", "en"]) {
      const page = await preview(await account.propose({ op, args }), {}, lang);
      const html = await page.clone().text();
      assert.match(html, /Travel.*1-book.*Ideas/);
      assert.match(html, /Everyone with access|Quienes tengan acceso|アクセスできる人/);
      if (op.endsWith("Group")) assert.match(html, /New section group name|Nombre del nuevo grupo de secciones|新しいセクション グループ名/);
      else assert.match(html, /New section name|Nombre de la nueva sección|新しいセクション名/);
      if (lang === "es") notebook.isShared = false;
      else if (lang === "ja") notebook.userRole = "Contributor";
      else notebook.displayName = "Another notebook";
      assert.match(await (await f.consent(page)).text(), /Not sent.*OneNote/);
      Object.assign(notebook, { isShared: true, userRole: "Owner", displayName: "Travel" });
    }
    assert.ok(calls.every(r => r.method === "GET"));
  });
}
