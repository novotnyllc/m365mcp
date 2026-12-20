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

async function fixture(t, action = op) {
  const ops = ["sharepoint.sites.followed", "sharepoint.lists.list", "sharepoint.items.list"];
  const create = action === "sharepoint.items.create";
  if (create) ops.pop();
  const state = setup(t, reads.filter(read => ops.includes(read.right.id)), changes.map(approvedChange));
  const account = await state.connect([...ops, action]);
  const column = { id: "eeeeeeee-1234-1234-1234-123456789012", name: "Title", displayName: "Title", hidden: false, readOnly: false,
    text: { allowMultipleLines: false, appendChangesToExistingText: false, maxLength: 255 } };
  const list = { id: listId, name: "Projects", sharepointIds, list: { template: "genericList", hidden: false }, columns: [column] };
  const current = { id: "42", sharepointIds: { ...sharepointIds, listItemId: "42" }, eTag: '"v1"',
    fields: { Title: "Old <button>title</button>", Body: "PRIVATE" } };
  const queue = [{ id: site, displayName: "Projects site", sharepointIds }, list, current];
  state.f.graph = () => Response.json({ value: [queue.shift()] });
  const args = {};
  for (const [index, key] of ["siteId", "listId", "itemId"].slice(0, ops.length).entries()) {
    args[key] = (await account.read(ops[index], args)).items[0].id;
  }
  state.f.graph = request => {
    if (request.method !== "GET") return new Response(null, { status: 503 });
    return Response.json(request.url.includes("/items/42") ? current : list);
  };
  return { ...state, account, current, list, request: { op: action, args: { ...args, title: "Final draft" } } };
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

test("creating one SharePoint item discloses list defaults and workflows and rechecks the destination", async t => {
  const { account, list, request, f, calls, preview, restart } = await fixture(t, "sharepoint.items.create");
  await assert.rejects(account.propose({ ...request, op }), /unavailable/);
  await assert.rejects(account.propose({ ...request, args: { ...request.args, fields: { Body: "extra" } } }), /invalid_arguments/);
  for (const lang of ["es", "ja", "en"]) {
    const proposal = await account.propose(request);
    const page = await preview(proposal, {}, lang);
    const html = await page.clone().text();
    for (const value of [site, listId, "Projects", "Final draft"]) assert.ok(html.includes(value));
    assert.match(html, /List defaults|valores predeterminados|既定値/);
    assert.match(html, /workflows|flujos de trabajo|ワークフロー/);
    assert.match(html, /If you approve this change|Si apruebas este cambio|この変更を承認すると/);
    assert.doesNotMatch(html, /PRIVATE|Old &lt;button|Change item title/);
    if (lang === "en") {
      assert.ok(calls.every(r => r.method === "GET"));
      assert.match(await (await f.consent(page)).text(), /Unknown.*new item.*SharePoint/);
      restart();
      assert.equal((await account.propose(request, proposal.intentId)).status, "Unknown");
    } else {
      if (lang === "es") list.name = "Different list";
      else list.columns[0].readOnly = true;
      assert.match(await (await f.consent(page)).text(), /Not sent/);
      list.name = "Projects";
      list.columns[0].readOnly = false;
    }
  }
  const writes = calls.filter(r => r.method !== "GET");
  assert.equal(writes.length, 1);
  assert.equal(writes[0].method, "POST");
  assert.ok(writes[0].url.endsWith("/lists/" + listId + "/items"));
  assert.deepEqual(await writes[0].json(), { fields: { Title: request.args.title } });
});
