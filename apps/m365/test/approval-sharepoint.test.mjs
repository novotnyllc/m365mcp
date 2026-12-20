import assert from "node:assert/strict";
import { test } from "node:test";
import { tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/sharepoint.ts";
import { reads } from "@m365mcp/graph/src/reads/sharepoint.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const op = "sharepoint.items.rename";
const siteId = "bbbbbbbb-1234-1234-1234-123456789012";
const webId = "cccccccc-1234-1234-1234-123456789012";
const listId = "dddddddd-1234-1234-1234-123456789012";
const sharepointIds = { tenantId: tid, siteId, webId, listId };
const site = "example.sharepoint.com," + siteId + "," + webId;

async function fixture(t) {
  const ops = ["sharepoint.sites.followed", "sharepoint.lists.list", "sharepoint.items.list"];
  const state = setup(t, reads.filter(read => ops.includes(read.right.id)), changes.map(approvedChange));
  const account = await state.connect([...ops, op]);
  const column = { id: "eeeeeeee-1234-1234-1234-123456789012", name: "Title", displayName: "Title", hidden: false, readOnly: false,
    text: { allowMultipleLines: false, appendChangesToExistingText: false, maxLength: 255 } };
  const list = { id: listId, name: "Projects", sharepointIds, list: { template: "genericList", hidden: false }, columns: [column] };
  const current = { id: "42", sharepointIds: { ...sharepointIds, listItemId: "42" }, eTag: '"v1"',
    fields: { Title: "Old <button>title</button>", Body: "PRIVATE" } };
  const queue = [{ id: site, displayName: "Projects site", sharepointIds }, list, current];
  state.f.graph = () => Response.json({ value: [queue.shift()] });
  const args = {};
  for (const [index, key] of ["siteId", "listId", "itemId"].entries()) {
    args[key] = (await account.read(ops[index], args)).items[0].id;
  }
  state.f.graph = request => {
    if (request.method !== "GET") return new Response(null, { status: 503 });
    return Response.json(request.url.includes("/items/42") ? current : list);
  };
  return { ...state, account, current, request: { op, args: { ...args, title: "Final draft" } } };
}

test("SharePoint discloses broad permission and automated notices while reviewing only the selected title", async t => {
  const { account, current, request, f, calls, preview } = await fixture(t);
  const proposal = await account.propose(request);
  for (const [lang, scope, workflow, action] of [
    ["en", "all sites you can edit", "workflows", "Change item title"],
    ["es", "todos los sitios que puedes editar", "flujos de trabajo", "Cambiar título del elemento"],
    ["ja", "編集できるすべてのサイト", "ワークフロー", "項目のタイトルを変更"],
  ]) {
    const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
    const html = await page.clone().text();
    for (const value of [site, listId, "Projects", "Old &lt;button&gt;title", "Final draft", scope, workflow, action]) {
      assert.ok(html.includes(value), value);
    }
    assert.doesNotMatch(html, /PRIVATE|ref_|<button>title/);
    if (lang === "ja") {
      current.eTag = '"v2"';
      assert.match(await (await f.consent(page)).text(), /Not sent/);
    }
  }
  assert.ok(calls.every(r => r.method === "GET"));
});

test("SharePoint sends one conditional title patch and preserves the receipt across a lost result", async t => {
  const { account, request, f, calls, preview, restart } = await fixture(t);
  const proposal = await account.propose(request);
  assert.match(await (await f.consent(await preview(proposal))).text(), /Unknown.*version history in SharePoint/);
  restart();
  assert.equal((await account.propose(request, proposal.intentId)).status, "Unknown");
  const updates = calls.filter(request => request.method === "PATCH");
  assert.equal(updates.length, 1);
  assert.deepEqual(await updates[0].json(), { Title: request.args.title });
  assert.equal(updates[0].headers.get("If-Match"), '"v1"');
});
