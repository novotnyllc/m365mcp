import assert from "node:assert/strict";
import { test } from "node:test";
import { createHash } from "node:crypto";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes, rootChanges, homeChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { createDocument, documentMime } from "@m365mcp/graph/src/documents.ts";
import { reads, officeReads, driveRootGet } from "@m365mcp/graph/src/reads/files.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const driveId = "b!drive";
const metadata = { sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
  webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" },
  eTag: '"v1"' };

test("every file review distinguishes confirmed metadata from stored content", () => {
  assert.equal(homeChanges.length, 6);
  for (const change of homeChanges) {
    assert.equal(change.right.revision, "5");
    const { translations } = approvedChange(change);
    assert.match(change.guidance.consequence, /top level of your own business OneDrive.*matching saved bytes and metadata/);
    assert.match(translations.es.consequence, /raíz de tu OneDrive de trabajo.*bytes guardados y los metadatos/);
    assert.match(translations.ja.consequence, /職場用 OneDrive のルート.*保存後のバイト列とメタデータの一致/);
  }
  assert.equal(changes.length, 6);
  for (const change of changes) {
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
    const ops = [...new Set([driveList, rootGet, "files.drive.root.children.list", ...change.requiresRights])];
    const selected = approvedChange(change);
    assert.equal(selected.scope, "shared");
    assert.equal(change.requiresProof, true);
    const producers = [...reads, ...officeReads, driveRootGet].filter(read => ops.includes(read.right.id));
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
      for (const field of [selected.submitLabel[lang], name, "SHA-256", "Root &lt;button&gt;", "<bdi>/</bdi>"]) {
        assert.ok(html.includes(field), field);
      }
      assert.match(html, /existing name|nombre ya existe|同じ名前/);
      assert.doesNotMatch(html, /ref_|downloadUrl|Parent ID|Current version|Replace entire file|b!drive|00000000-/);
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

for (const change of homeChanges) {
  const { op } = change.operation;
  test(op + " browser approval verifies exact saved bytes and a replay returns only the prior receipt", async t => {
    const format = op.split(".")[1];
    const create = op.endsWith(".createInRoot");
    const mime = format === "text" ? "text/plain" : documentMime[format];
    const name = "Proposal." + (format === "text" ? "txt" : format);
    const producer = create ? "files.drive.root.get" : "files.drive.root.children.list";
    const ops = [...new Set(["files.drives.list", producer, "files.drive.root.children.list", ...change.requiresRights])];
    const producers = [...reads, ...officeReads, driveRootGet].filter(read => ops.includes(read.right.id));
    const { f, calls, connect, preview, restart } = setup(t, producers, [approvedChange(change)]);
    const account = await connect([...ops, op]);
    const root = { id: "root-opaque", root: {}, folder: {}, parentReference: { driveId }, sharepointIds: metadata.sharepointIds };
    const actor = { user: { id: oid } };
    const original = format === "text" ? new TextEncoder().encode("Draft note") : createDocument(format, "Draft note");
    let bytes = original;
    const item = { ...metadata, name, id: "item-opaque", size: bytes.length, file: { mimeType: mime }, cTag: "before",
      createdBy: actor, lastModifiedBy: actor, parentReference: { id: root.id, driveId,
        path: "/drives/b!drive/root:", siteId: metadata.sharepointIds.siteId } };
    f.graph = async request => {
      const { pathname } = new URL(request.url);
      if (pathname === "/v1.0/me/drives") return Response.json({ value: [{ id: driveId, driveType: "business", name: "Work", owner: actor }] });
      if (pathname === "/v1.0/me/drive/root") return Response.json(root);
      if (pathname.endsWith("/root/children")) return Response.json({ value: [item] });
      if (request.method === "PUT") {
        bytes = new Uint8Array(await request.arrayBuffer());
        Object.assign(item, { size: bytes.length, cTag: "after", eTag: '"saved"' });
        return Response.json({ ...item, sharepointIds: undefined }, { status: create ? 201 : 200 });
      }
      if (pathname.endsWith("/contentStream")) return new Response(bytes, {
        status: format === "text" ? 206 : 200,
        headers: { "Content-Type": mime, ...(format === "text" && { "Content-Range": "bytes 0-" + (bytes.length - 1) + "/" + bytes.length }) },
      });
      return Response.json(item);
    };
    const drive = (await account.read("files.drives.list")).items[0].id;
    const ref = (await account.read(producer, { driveId: drive })).items[0].id;
    const request = { op, args: { driveId: drive, driveItemId: ref,
      ...(create ? { name, text: "Final note" } : { find: "Draft", replacement: "Final" }) } };
    if (!create) {
      const old = await preview(await account.propose(request));
      item.eTag = '"changed"';
      assert.match(await (await f.consent(old)).text(), /Not sent/);
      assert.ok(calls.every(req => req.method === "GET"));
      item.eTag = metadata.eTag;
    }
    const proposal = await account.propose(request);
    for (const lang of ["es", "ja", "en"]) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      assert.match(html, /matching saved bytes|bytes guardados|保存後のバイト列/);
      assert.ok(html.includes(name) && html.includes("<bdi>/</bdi>") && html.includes("SHA-256"));
      assert.doesNotMatch(html, /b!drive|root-opaque|item-opaque|00000000-|ref_|downloadUrl/);
      if (lang === "en") assert.match(await (await f.consent(page)).text(), /Completed/);
    }
    const writes = calls.filter(req => req.method === "PUT");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].headers.get("If-Match"), create ? null : metadata.eTag);
    assert.deepEqual(calls.slice(-4).map(req => req.method), ["PUT", "GET", "GET", "GET"]);
    assert.ok(calls.at(-2).url.endsWith("/contentStream"));
    const count = calls.length;
    restart();
    const receipt = await account.propose(request, proposal.intentId);
    assert.equal(receipt.status, "Completed");
    assert.doesNotMatch(JSON.stringify(receipt), /item-opaque|root-opaque|b!drive|ref_|downloadUrl/);
    assert.equal(calls.length, count);
  });
}
