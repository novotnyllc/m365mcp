import assert from "node:assert/strict";
import { test } from "node:test";
import { changes } from "@m365mcp/graph/src/changes/onenote.ts";
import { reads } from "@m365mcp/graph/src/reads/onenote.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

async function fixture(t) {
  const ops = ["onenote.notebooks", "onenote.notebookSections", "onenote.pages"];
  const selected = changes.map(approvedChange);
  assert.ok(selected.every(item => item.scope === "shared"));
  const state = setup(t, reads.filter(read => ops.includes(read.right.id)), selected);
  const account = await state.connect([...ops, ...changes.map(c => c.right.id)]);
  const notebook = { id: "1-book", displayName: "Travel", userRole: "Owner", isShared: true, isDefault: false };
  const lastModifiedDateTime = "2026-04-21T03:00:00Z";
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
    return Response.json(request.url.includes("/pages/") ? page : section);
  };
  const common = { notebookId, sectionId, text: "Bring <button>tea</button>" };
  return { ...state, account, notebook,
    create: { op: "onenote.createPage", args: { ...common, title: "Picnic" } },
    append: { op: "onenote.appendPage", args: { ...common, pageId } } };
}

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
