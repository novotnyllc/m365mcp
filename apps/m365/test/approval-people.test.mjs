import assert from "node:assert/strict";
import { test } from "node:test";
import { client } from "@m365mcp/broker/src/clients.ts";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/people.ts";
import { reads } from "@m365mcp/graph/src/reads/people.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const name = { givenName: "Jo", surname: "Example" };
const folder = { displayName: "Partners" };
const cases = [
  ["create", "POST", "/v1.0/me/contacts", name],
  ["createFolder", "POST", "/v1.0/me/contactFolders", folder],
  ["createInFolder", "POST", "/beta/me/contactFolders/Folder%3D/contacts", name],
  ["createChildFolder", "POST", "/beta/me/contactFolders/Folder%3D/childFolders", folder],
  ["renameFolder", "PATCH", "/beta/me/contactFolders/Folder%3D", folder],
  ["update", "PATCH", "/v1.0/me/contacts/Contact%3D", { displayName: "Jo Example" }],
  ["delete", "DELETE", "/v1.0/me/contacts/Contact%3D", {}],
];

for (const [action, method, path, body] of cases) {
  const op = "people.contacts." + action;
  test(op + " binds only the approved contact operation, location and fields to the signed-in account", async t => {
    const custom = path.startsWith("/beta/");
    const root = method === "POST" && !custom;
    const source = custom ? "people.contacts.folders" : "people.contacts.list";
    const choices = changes.map(approvedChange);
    const approval = choices.find(c => c.change.right.id === op);
    assert.equal(approval.scope, "personal");
    assert.equal(approval.change.requiresProof, !root);
    assert.throws(() => approvedChange({ ...approval.change }), /Unreviewed/);
    const { f, connect, calls, preview, restart } = setup(t, reads.filter(r => r.right.id === source), choices);
    const account = await connect(root ? [op] : [source, op]);
    const target = custom ? { id: "Folder=", displayName: "Local", wellKnownName: null }
      : { id: "Contact=", displayName: "Pat Example", companyName: null, "@odata.etag": 'W/"v1"' };
    f.graph = () => Response.json({ value: [target] });
    const args = { ...body };
    if (!root) args[custom ? "folderId" : "contactId"] = (await account.read(source)).items[0].id;
    f.graph = request => {
      if (request.method !== "GET") throw Error("lost response");
      return Response.json({ ...target, personalNotes: "PRIVATE", emailAddresses: [{ address: "PRIVATE" }] });
    };
    const request = { op, args };
    for (const sibling of choices.filter(c => c !== approval)) {
      await assert.rejects(account.propose({ op: sibling.change.operation.op, args }), /unavailable/);
    }
    for (const extra of [{ emailAddresses: [] }, { members: [] }, { notify: true }, { owner: oid }]) {
      await assert.rejects(account.propose({ op, args: { ...args, ...extra } }), /invalid_arguments/);
    }
    if (!root) {
      const page = await preview(await account.propose(request));
      if (custom) target.wellKnownName = "contacts";
      else if (method === "DELETE") target["@odata.etag"] = 'W/"v2"';
      else target.displayName = "Different contact";
      assert.match(await (await f.consent(page)).text(), /Not sent.*Outlook/);
      if (custom) target.wellKnownName = null;
      else Object.assign(target, { displayName: "Pat Example", "@odata.etag": 'W/"v1"' });
    }
    const proposal = await account.propose(request);
    for (const lang of ["es", "ja", "en"]) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      const copy = lang === "en" ? approval.change.guidance : approval.translations[lang];
      for (const shown of [tid, oid, client, approval.submitLabel[lang], ...Object.values(body),
        ...(root ? [path.slice(5)] : [target.id, target.displayName])]) assert.ok(html.includes(shown), shown);
      assert.doesNotMatch(html, /PRIVATE|ref_|wellKnownName|Send message now/);
      if (body === name) assert.match(copy.consequence, /No message or invitation|No se enviarán mensajes ni invitaciones|メッセージや招待は送信しません/);
      if (method === "DELETE") assert.match(copy.consequence, /saved details|datos guardados|保存されている詳細/);
      if (method === "PATCH") assert.match(copy.consequence, /simultaneous|simultáneo|同時/);
      if (lang === "en") {
        assert.ok(calls.every(r => r.method === "GET"));
        assert.equal(await (await f.consent(page)).text(), "Unknown. " + copy.reconcile);
      }
    }
    restart();
    assert.equal((await account.propose(request, proposal.intentId)).status, "Unknown");
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].method, method);
    assert.equal(writes[0].url, "https://graph.microsoft.com" + path);
    if (method === "DELETE") {
      assert.equal(writes[0].headers.get("If-Match"), 'W/"v1"');
      assert.equal(writes[0].body, null);
    } else assert.deepEqual(await writes[0].json(), body);
  });
}
