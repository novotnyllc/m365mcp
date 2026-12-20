import assert from "node:assert/strict";
import { test } from "node:test";
import { createHash } from "node:crypto";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes, rootChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { createDocument, documentMime } from "@m365mcp/graph/src/documents.ts";
import { reads, officeReads, driveRootGet } from "@m365mcp/graph/src/reads/files.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const driveId = "b!drive";
const metadata = { sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
  webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" },
  eTag: '"v1"' };

test("every file review distinguishes confirmed metadata from stored content", () => {
  const actions = [...changes, ...rootChanges];
  assert.equal(actions.length, 9);
  for (const change of actions) {
    assert.equal(change.right.revision, "4");
    const { translations } = approvedChange(change);
    assert.match(change.guidance.consequence, /provider acceptance and file metadata. Stored bytes are not read back\./);
    assert.match(translations.es.consequence, /proveedor aceptó la carga.*metadatos.*No se vuelven a leer los bytes almacenados/);
    assert.match(translations.ja.consequence, /アップロードを受け付け.*メタデータ.*保存されたバイト列は読み直しません/);
  }
});

for (const change of changes) {
  const { op } = change.operation;
  test(op + " shows the exact target and reviewed file, then rechecks authority", async t => {
    const selected = approvedChange(change);
    assert.equal(selected.scope, "shared");
    const ops = ["files.drives.list", "files.drive.root.children.list", "files.drive.item.children.list", ...change.requiresRights];
    const producers = [...reads, ...officeReads].filter(read => ops.includes(read.right.id));
    const { f, calls, connect, preview } = setup(t, producers, [selected]);
    const account = await connect([...ops, op]);
    const format = op.split(".")[1];
    const create = op.endsWith(".create");
    const name = "Draft." + (format === "text" ? "txt" : format);
    const text = "Draft note";
    const before = format === "text" ? new TextEncoder().encode(text) : createDocument(format, text);
    const parent = { ...metadata, id: "parent", name: "Board notes", folder: {}, size: 0,
      parentReference: { id: "root", driveId, path: "/drive/root:" } };
    const parentReference = { id: parent.id, driveId, path: "/drive/root:/Board%20notes" };
    const item = create ? { ...metadata, parentReference, id: "folder", name: "Notes", folder: {}, size: 0 }
      : { ...metadata, parentReference, id: "file", name, file: { mimeType: format === "text" ? "text/plain" : documentMime[format] },
        size: before.length, cTag: "content" };
    f.graph = () => Response.json({ value: [{ id: driveId, driveType: "business", name: "Work", owner: { user: { id: oid } } }] });
    const drive = (await account.read(ops[0])).items[0].id;
    f.graph = () => Response.json({ value: [parent] });
    const folder = (await account.read(ops[1], { driveId: drive })).items[0].id;
    f.graph = () => Response.json({ value: [item] });
    const ref = (await account.read(ops[2], { driveId: drive, driveItemId: folder })).items[0].id;
    f.graph = request => {
      if (request.url.endsWith("/contentStream")) return new Response(before, {
        status: format === "text" ? 206 : 200, headers: format === "text" ?
          { "Content-Type": "text/plain", "Content-Range": "bytes 0-" + (before.length - 1) + "/" + before.length } :
          { "Content-Type": documentMime[format] },
      });
      return Response.json(item);
    };
    const args = { driveId: drive, driveItemId: ref,
      ...(create ? { name, text: "Draft <button>" } : { find: "Draft", replacement: "Final <button>" }) };
    const stale = await preview(await account.propose({ op, args }));
    const path = parentReference.path;
    parentReference.path = "/drive/root:/Archive";
    assert.match(await (await f.consent(stale)).text(), /Not sent.*OneDrive/);
    parentReference.path = path;
    const proposal = await account.propose({ op, args });
    for (const lang of ["en", "es", "ja"]) {
      const next = await account.propose({ op, args }, proposal.intentId);
      const page = await preview(next, {}, lang);
      const html = await page.clone().text();
      const copy = lang === "en" ? change.guidance : selected.translations[lang];
      for (const field of [name, driveId, metadata.sharepointIds.siteId, "SHA-256", "&lt;button&gt;", selected.submitLabel[lang]]) {
        assert.ok(html.includes(field), field);
      }
      const folderLabel = { en: "Folder path in this drive", es: "Ruta de la carpeta en esta unidad", ja: "このドライブ内のフォルダーのパス" };
      assert.ok(html.includes(folderLabel[lang]));
      assert.ok(html.includes(create ? "/Board notes/Notes</bdi>" : "/Board notes</bdi>"));
      assert.doesNotMatch(html, /ref_|downloadUrl|<button>|Board%20notes|drive\/root:/);
      if (create) {
        assert.match(copy.consequence, /existing name|nombre ya existe|同じ名前/);
      } else {
        assert.match(copy.consequence, /entire file|archivo entero|ファイル全体/);
        assert.match(copy.consequence, /concurrent edit|cambios simultáneos|同時編集/);
        if (format !== "text") assert.match(copy.consequence, /layout|diseño|レイアウト/);
        assert.ok(html.includes(createHash("sha256").update(before).digest("base64url")));
      }
      if (lang === "ja") {
        if (create) await f.revoke(account.access);
        else item.eTag = '"v2"';
        const response = await f.consent(page);
        if (create) assert.equal(response.status, 400);
        else assert.match(await response.text(), /Not sent.*OneDrive/);
      }
    }
    assert.ok(calls.every(r => r.method === "GET"));
  });
}

for (const change of rootChanges) {
  const { op } = change.operation;
  test(op + " binds the verified business drive root and never retries a filename conflict", async t => {
    const driveList = "files.drives.list";
    const rootGet = "files.drive.root.get";
    const ops = [driveList, rootGet, "files.drive.root.children.list", ...change.requiresRights];
    const selected = approvedChange(change);
    assert.equal(selected.scope, "shared");
    assert.equal(change.requiresProof, true);
    const producers = [...reads, driveRootGet].filter(read => ops.includes(read.right.id));
    const { f, calls, connect, preview, restart } = setup(t, producers, [selected, ...changes.map(approvedChange)]);
    const account = await connect([...ops, op]);
    const root = { id: "root", root: {}, folder: {}, parentReference: { driveId }, sharepointIds: metadata.sharepointIds };
    f.graph = () => Response.json({ value: [{ id: driveId, driveType: "business", name: "Work", owner: { user: { id: oid } } }] });
    const drive = (await account.read(driveList)).items[0].id;
    f.graph = () => Response.json({ value: [{ ...metadata, id: "other", name: "Other", folder: {}, size: 0,
      parentReference: { id: "root", driveId, path: "/drive/root:" } }] });
    const folder = (await account.read("files.drive.root.children.list", { driveId: drive })).items[0].id;
    f.graph = req => req.method === "GET" ? Response.json(root) : new Response(null, { status: 409 });
    const rootId = (await account.read(rootGet, { driveId: drive })).items[0].id;
    const format = op.split(".")[1];
    const name = "Proposal." + (format === "text" ? "txt" : format);
    const args = { driveId: drive, driveItemId: rootId, name, text: "Root <button>" };
    const request = { op, args };
    await assert.rejects(account.propose({ op, args: { ...args, driveItemId: folder } }));
    await assert.rejects(account.propose({ op: "files." + format + ".create", args }), /unavailable/);
    const prior = await preview(await account.propose(request));
    root.sharepointIds = { ...metadata.sharepointIds, siteId: metadata.sharepointIds.webId };
    assert.match(await (await f.consent(prior)).text(), /Not sent.*OneDrive/);
    root.sharepointIds = metadata.sharepointIds;
    const proposal = await account.propose(request);
    for (const lang of ["es", "ja", "en"]) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      for (const field of [selected.submitLabel[lang], name, driveId, metadata.sharepointIds.siteId, "SHA-256", "Root &lt;button&gt;", "<bdi>/</bdi>"]) {
        assert.ok(html.includes(field), field);
      }
      assert.match(html, /existing name|nombre ya existe|同じ名前/);
      assert.doesNotMatch(html, /ref_|downloadUrl|Parent ID|Current version|Replace entire file/);
      if (lang === "en") {
        assert.ok(calls.every(r => r.method === "GET"));
        assert.match(await (await f.consent(page)).text(), /Rejected.*OneDrive/);
      }
    }
    restart();
    assert.equal((await account.propose(request, proposal.intentId)).status, "Rejected");
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].method, "PUT");
    const url = new URL(writes[0].url);
    assert.equal(url.pathname, "/v1.0/drives/" + driveId + "/items/root:/" + name + ":/content");
    assert.equal(url.searchParams.get("@microsoft.graph.conflictBehavior"), "fail");
  });
}
