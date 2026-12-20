import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange, isChangeContract } from "../../src/change.ts";
import { changes, rootChanges, homeChanges } from "../../src/changes/documents.ts";
import { copyRootText } from "../../src/changes/documents-transfer.ts";
import { createRootWorkbook } from "../../src/changes/documents-xlsx.ts";
import { createWorkbook } from "../../src/documents-workbook.ts";
import type { Format } from "../../src/changes/documents-target.ts";
import { createDocument, documentMime, readDocument, updateDocument } from "../../src/documents.ts";
import { listDrives, rootChildren, itemChildren, reads, officeReads, driveRootGet, rootByName, itemGet, itemVersions, textRange } from "../../src/reads/files.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const tid = "00000000-0000-0000-0000-000000000001";
const siteId = "00000000-0000-0000-0000-000000000002";
const webId = "00000000-0000-0000-0000-000000000003";
const listId = "00000000-0000-0000-0000-000000000004";
const driveId = "b!drive";
const metadata = { sharepointIds: { tenantId: tid, siteId, webId, listId }, eTag: '"v1"' };
const folder = { ...metadata, id: "folder", name: "Notes", folder: {}, size: 0, parentReference: { id: "root", driveId, path: "/drive/root:" } };
const root = { id: "root", root: {}, folder: {}, parentReference: { driveId }, sharepointIds: metadata.sharepointIds };
const mime = { text: "text/plain", ...documentMime };
const formats = ["text", "docx", "pptx"] as const;
const resource = "https://graph.microsoft.com/v1.0/drives/b!drive/items/";
const find = "Draft", replacement = "Final & $1", text = "Draft note";

function hash(bytes: Uint8Array) {
  return createHash("sha256").update(bytes).digest("base64url");
}

const rows = [["Alpha", 7], ["Beta", 12]];
async function setup(t: TestContext, format: Format | "xlsx", create: boolean, driveType = "business", inRoot = false, byName = false) {
  const action = format === "xlsx" ? createRootWorkbook : inRoot ? homeChanges.find(c => c.right.id === "files." + format + (create ? ".createInRoot" : ".replaceInRoot")) : changes.find(c => c.right.id === "files." + format + (create ? ".create" : ".replace"));
  assert.ok(action);
  const name = "First note." + (format === "text" ? "txt" : format);
  const before = format === "xlsx" ? createWorkbook(rows) : format === "text" ? new TextEncoder().encode("\ufeffDraft note\r\n") : createDocument(format, text);
  const expected = format === "xlsx" ? before : create ? format === "text" ? new TextEncoder().encode(text) : createDocument(format, text) :
    format === "text" ? new TextEncoder().encode("\ufeffFinal & $1 note\r\n") : updateDocument(format, before, find, replacement);
  const file = { ...metadata, id: "file", name, file: { mimeType: mime[format] }, cTag: "content",
    parentReference: inRoot ? { id: root.id, driveId, path: "/drives/b!drive/root:", siteId } :
      { id: "folder", driveId, path: "/drives/b!drive/root:/Notes" }, size: before.length,
    ...(inRoot && { createdBy: { user: { id: "subject" } }, lastModifiedBy: { user: { id: "subject" } } }) };
  const item = create ? folder : file;
  const result = { ...file,
    size: expected.length, eTag: '"v2"', cTag: "saved", "@microsoft.graph.downloadUrl": "hidden" };
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const available = byName ? [listDrives, driveRootGet, rootByName, itemGet, textRange, ...officeReads] :
    [...new Set([...reads, ...officeReads, driveRootGet])];
  const reader = new MailReader(() => ({
    async put(_, value, _expiry, check) {
      check();
      const key = String(records.size + 1).padStart(43, "x");
      records.set(key, value);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, byName ? [...available, itemChildren, itemVersions] : available);
  const grant: GraphGrant = {
    identity: { tid, oid: "subject" }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: [action.right, ...available.map(read => read.right)],
    recheck() {},
    async dispatch(_, prepare) { return prepare("fixture")(); },
  };
  const calls: Request[] = [];
  const responses = [
    () => Response.json({ value: [{ id: driveId, driveType, name: "Local", owner: { user: { id: "subject" } } }] }),
    () => Response.json(inRoot && create || byName ? root : { value: [item] }),
  ];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const drive = (await reader.read(grant, listDrives.right.id, {})).items[0]?.id;
  const parent = (await reader.read(grant, inRoot && create || byName ? driveRootGet.right.id : rootChildren.right.id, { driveId: drive })).items[0]?.id;
  const lookup = { driveId: drive, driveItemId: parent, name };
  if (byName) responses.push(() => Response.json(file));
  const ref = byName ? (await reader.read(grant, rootByName.right.id, lookup)).items[0]?.id : parent;
  const args = { driveId: drive, driveItemId: ref, ...(format === "xlsx" ? { name, rows } : create ? { name, text } : { find, replacement }) };
  const meta = () => Response.json(inRoot && create ? root : item);
  const content = () => new Response(before, { status: format === "text" ? 206 : 200,
    headers: { "Content-Type": mime[format], ...(format === "text" &&
      { "Content-Range": "bytes 0-" + (before.length - 1) + "/" + before.length }) } });
  const checks = create ? [meta] : [...(inRoot ? [() => Response.json(root)] : []), meta, content, meta];
  const stream = (bytes = expected) => new Response(bytes, { status: format === "text" ? 206 : 200,
    headers: { "Content-Type": mime[format], ...(format === "text" &&
      { "Content-Range": "bytes 0-" + (bytes.length - 1) + "/" + bytes.length }) } });
  const readback = [() => Response.json(result), () => stream(), () => Response.json(result)];
  return { grant, stream, readback, calls, responses, checks, result, args, item, before, expected, name, action, reader, lookup, file,
    plan: (input: unknown = args) => action.plan(grant, input, reader) };
}

test("closed candidates pin the two distinct PUT sources and each selected read authority", () => {
  assert.equal(changes.length, 6);
  const injected = { documentAction: "docx.create", path: "/me" } as const;
  assert.throws(() => defineChange(injected));
  for (const c of changes) {
    assert.ok(isChangeContract(c));
    assert.ok(c.requiresProof);
    assert.equal(c.right.revision, "4");
    assert.match(c.guidance.consequence, /Success confirms provider acceptance and file metadata/);
    const { version, operationId, path, method, scope, documentation, preconditions } = c.transport;
    const create = c.right.id.endsWith(".create");
    assert.deepEqual([version, method, scope, documentation], ["v1.0", "PUT", "Files.ReadWrite", "driveitem-put-content"]);
    assert.equal(path, "/drives/{drive-id}/items/{driveItem-id}" + (create ? ":/{name}:/content" : "/content"));
    assert.equal(operationId, create ? "v1.0:api/driveitem-put-content.md#PUT /drives/{}/items/{}:/{}:/content" : "drives.UpdateItemsContent");
    const transport = JSON.parse(preconditions);
    assert.equal(transport.condition, create ? "@microsoft.graph.conflictBehavior=fail" : "If-Match");
    assert.deepEqual(transport.preflights, c.preflights);
    assert.equal(Boolean(transport.verifyIncompleteTextReplacement), c.right.id === "files.text.replace");
    if (c.right.id === "files.text.replace") {
      assert.equal(transport.verifyIncompleteTextReplacement.operationId, "drives.GetItems");
      assert.equal(transport.verifyIncompleteTextReplacement.scope, "Files.Read");
    }
    assert.deepEqual(c.preflights.map(p => [p.version, p.method, p.operationId, p.scope, p.consumer]), [
      ["v1.0", "GET", "drives.GetItems", "Files.Read", operationId],
      ...(!create ? [["beta", "GET", "drives.GetItemsContentStream", "Files.Read", operationId]] : []),
    ]);
    assert.deepEqual(c.requiresRights, ["files.drive.item.get",
      ...(!create ? [transport.format === "text" ? "files.textRange" : "files.document." + transport.format] : [])]);
  }
});

for (const format of formats) for (const create of [true, false]) {
  test(format + (create ? " fail-if-exists create" : " conditional file replacement") + " sends only the reviewed bytes", async t => {
    const { plan, args, responses, checks, result, expected, before, name, calls, item } = await setup(t, format, create);
    const proposal = plan();
    responses.push(...checks, ...checks, () => Response.json(result, { status: create ? 201 : 200 }));
    const approved = await proposal.review();
    assert.ok(approved.expiresAt && approved.expiresAt > Date.now());
    assert.equal(approved.target, hash(new TextEncoder().encode(JSON.stringify(["files.drive", driveId]))));
    assert.ok(approved.fields.some(f => f.value === hash(expected)));
    assert.equal(approved.fields.find(f => f.label === "Folder path")?.value, "/Notes");
    if (!create) assert.ok(approved.fields.some(f => f.value === hash(before)));
    assert.doesNotMatch(JSON.stringify(approved), /ref_|fixture|downloadUrl/);
    const dispatch = plan(JSON.parse(JSON.stringify(args)));
    assert.deepEqual(await dispatch.review(), approved);
    const start = dispatch.prepare(approved, "fixture");
    const count = calls.length;
    const pending = start();
    assert.equal(calls.length, count + 1);
    assert.deepEqual(await pending, { status: "Completed" });
    assert.throws(() => dispatch.prepare(approved, "fixture"));
    await assert.rejects(start());
    await assert.rejects(dispatch.review());
    const uploads = calls.filter(c => c.method === "PUT");
    assert.equal(uploads.length, 1);
    const [put] = uploads;
    assert.ok(put);
    assert.ok(calls.every(req => req.redirect === "manual" && req.headers.get("Authorization") === "Bearer fixture"));
    assert.equal(put.url, resource + (create ? "folder:/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=fail" : "file/content"));
    assert.equal(put.headers.get("If-Match"), create ? null : item.eTag);
    assert.equal(put.headers.get("Content-Type"), "text/plain");
    const bytes = new Uint8Array(await put.arrayBuffer());
    assert.deepEqual(bytes, expected);
    if (format !== "text") assert.equal(readDocument(format, bytes).text, create ? text : replacement + " note");
    const gets = calls.slice(2, -1);
    assert.equal(gets.length, create ? 2 : 6);
    if (!create) {
      assert.equal(gets[1]?.url, "https://graph.microsoft.com/beta/drives/b!drive/items/file/contentStream");
      assert.equal(gets[1]?.headers.get("Accept-Encoding"), "identity");
      assert.equal(gets[4]?.headers.get("Accept-Encoding"), "identity");
      assert.equal(gets[1]?.headers.get("Range"), format === "text" ? "bytes=0-" + (before.length - 1) : null);
      assert.equal(gets[0]?.url, gets[2]?.url);
    }
  });
}

test("only simple new names and plain text are accepted, before any provider check", async t => {
  const { plan, args, calls } = await setup(t, "docx", true);
  for (const name of ["a.txt", "../a.docx", "a%2fb.docx", "a#b.docx", "a:b.docx", "b?.docx", ".a.docx", "a .docx",
    "CON.docx", "lPt2.docx", "a_vti_b.docx", "x.exe.docx", "a.docx\n", "a\\b.docx", "a ".repeat(80) + "b.docx"]) {
    assert.throws(() => plan({ ...args, name }), { code: "invalid_arguments" });
  }
  for (const extra of [{ text: "a\u202eb" }, { text: "a\n" }, { text: "x".repeat(4001) }, { text: "" },
    { url: "https://example.invalid" }, { bytes: "arbitrary" }, { driveItemId: "folder" }, { driveId }]) {
    assert.throws(() => plan({ ...args, ...extra }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 2);
});

test("foreign, shared, stale and misclassified targets stop before an upload", async t => {
  for (const create of [true, false]) await t.test(create ? "folder" : "file", async t => {
    const { plan, responses, calls, item } = await setup(t, "docx", create);
    for (const delta of [{ id: "other" }, { shared: {} }, { package: {} }, { pendingOperations: {} }, { deleted: {} },
      { remoteItem: {} }, { malware: {} }, { eTag: 'W/"weak"' }, { eTag: "*" }, { sharepointIds: { ...metadata.sharepointIds, tenantId: webId } },
      { parentReference: { id: "root", driveId: "b!other" } }, create ? { folder: undefined } : { eTag: '"changed"' }]) {
      responses.push(() => Response.json({ ...item, ...delta }));
      await assert.rejects(plan().review());
    }
    assert.equal(calls.filter(req => req.method !== "GET" || req.url.endsWith("contentStream")).length, 0);
  });
});

test("personal drives and stale prerequisite contracts cannot authorize an upload", async t => {
  const { grant, plan, calls } = await setup(t, "docx", false, "personal");
  await assert.rejects(plan().review());
  grant.rights = grant.rights.map(r => r.id === "files.document.docx" ? { ...r, limits: "older" } : r);
  assert.throws(() => plan(), { code: "unavailable" });
  assert.equal(calls.length, 2);
});

test("the content preflight rejects redirects, changed metadata and unapproved replacement bytes", async t => {
  const { plan, responses, checks, calls, item, before } = await setup(t, "text", false);
  responses.push(() => Response.json(item), () => Response.redirect("https://example.invalid/forbidden"));
  await assert.rejects(plan().review());
  responses.push(...checks.slice(0, 2), () => Response.json({ ...item, cTag: "new" }));
  await assert.rejects(plan().review());
  responses.push(...checks, ...checks);
  const p = plan();
  const review = await p.review();
  before[before.length - 3] = 97;
  await p.review();
  assert.throws(() => p.prepare(review, "fixture"));
  assert.ok(calls.every(c => c.method === "GET" && new URL(c.url).hostname === "graph.microsoft.com"));
});

test("ambiguous and missing edits cannot produce a prepared request", async t => {
  const { plan, args, responses, checks } = await setup(t, "text", false);
  for (const find of ["t", "not present"]) {
    responses.push(...checks);
    await assert.rejects(plan({ ...args, find }).review(), { code: "invalid_arguments" });
  }
});

test("proof withdrawal before dispatch prevents the PUT even after preparation", async t => {
  const { grant, plan, responses, checks, calls } = await setup(t, "pptx", false);
  responses.push(...checks);
  const p = plan();
  const start = p.prepare(await p.review(), "fixture");
  grant.rights = grant.rights.filter(r => r.id !== "files.drive.root.children.list");
  await assert.rejects(start(), { code: "unavailable" });
  assert.ok(calls.every(c => c.method === "GET"));
});

test("conflicts, ambiguous successes, throttling and lost responses never retry", async t => {
  for (const status of [409, 412, 423, 429, 503, 302, 200, 201, 0]) await t.test(String(status), async t => {
    const { plan, responses, checks, result, calls } = await setup(t, "docx", false);
    responses.push(...checks, () => {
      if (!status) throw new Error("response lost");
      return Response.json({ ...result, id: "different" }, { status });
    });
    const p = plan();
    const start = p.prepare(await p.review(), "fixture");
    assert.deepEqual(await start(), [409, 412, 423].includes(status) ? { status: "Rejected", conflict: true } :
      status === 429 ? { status: "Rejected" } : { status: "Unknown" });
    assert.equal(calls.filter(c => c.method === "PUT").length, 1);
  });
});

test("an approval object cannot mutate the prepared version or redirect a later upload", async t => {
  const { plan, responses, checks, calls, result } = await setup(t, "text", false);
  responses.push(...checks, () => Response.json(result));
  const p = plan();
  const review = await p.review();
  const approved = structuredClone(review);
  const guard = review.preconditions;
  assert.ok(guard && typeof guard === "object" && "item" in guard && guard.item && typeof guard.item === "object");
  Object.assign(guard.item, { eTag: '"substitute"', id: "other" });
  assert.deepEqual(await p.prepare(approved, "fixture")(), { status: "Completed" });
  const put = calls.at(-1);
  assert.equal(put?.headers.get("If-Match"), '"v1"');
  assert.equal(put?.url, resource + "file/content");
});

test("a destination change requires a new review even when the same bytes would be created", async t => {
  const { plan, item, responses, checks, calls } = await setup(t, "docx", true);
  responses.push(...checks, () => Response.json({ ...item, eTag: '"v2"', name: "Moved" }));
  const p = plan();
  const before = await p.review();
  await p.review();
  assert.throws(() => p.prepare(before, "fixture"));
  assert.ok(calls.every(c => c.method === "GET"));
});

test("a mismatched saved name or format cannot confirm success or trigger a second try", async t => {
  for (const delta of [{ name: "renamed.docx" }, { file: { mimeType: "text/plain" } }, { size: 0 }, { shared: {} }]) {
    await t.test(Object.keys(delta)[0] ?? "", async t => {
      const { plan, responses, checks, result, calls } = await setup(t, "docx", true);
      responses.push(...checks, () => Response.json({ ...result, ...delta }, { status: 201 }));
      const p = plan();
      assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
      assert.equal(calls.filter(c => c.method === "PUT").length, 1);
    });
  }
});

test("an authenticated, decoded folder path distinguishes same-name targets without disclosing provider URLs", async t => {
  for (const create of [true, false]) await t.test(create ? "folder" : "file", async t => {
    const { plan, responses, checks, item, calls } = await setup(t, "text", create);
    const row = (ancestor: string) => () => Response.json({ ...item, webUrl: "https://example.invalid/hidden",
      parentReference: { ...item.parentReference, path: "/drives/b!drive/root:/" + ancestor + (create ? "" : "/Notes") } });
    const content = checks[1];
    for (const ancestor of ["My%20files/%E6%97%A5%E6%9C%AC", "Moved"]) {
      const meta = row(ancestor);
      responses.push(meta, ...(!create && content ? [content, meta] : []));
    }
    const p = plan();
    const approved = await p.review();
    assert.equal(approved.fields.find(f => f.label === "Folder path")?.value, "/My files/日本/Notes");
    assert.doesNotMatch(JSON.stringify(approved), /https:|\/drives\/b!|\/drive\/root:|%20|hidden/);
    const current = await p.review();
    assert.equal(current.fields.find(f => f.label === "Folder path")?.value, "/Moved/Notes");
    assert.throws(() => p.prepare(approved, "fixture"));
    assert.ok(calls.every(req => req.method === "GET" && !req.url.includes("Moved")));
  });
});

test("missing, foreign, ambiguous and malformed paths cannot reach approval or content", async t => {
  const { plan, item, responses, calls } = await setup(t, "text", false);
  for (const path of [undefined, "", "/drives/b!other/root:/Notes", "https://example.invalid/drive/root:/Notes",
    "/drive/root:Notes", "/drive/root://Notes", "/drive/root:/Notes/", "/drive/root:/Unsafe%2FNotes",
    "/drive/root:/%5CNotes", "/drive/root:/%252e%252e", "/drive/root:/%FF", "/drive/root:/%2E%2E",
    "/drive/root:/%00", "/drive/root:/a%20", "/drive/root:/%E2%80%AE", "/drive/root:/a?token=x",
    "/drive/root:/a#url", "/drive/root:/a%3A", "/drive/root:/" + "a".repeat(256)]) {
    responses.push(() => Response.json({ ...item, parentReference: { ...item.parentReference, path } }));
    await assert.rejects(plan().review(), { code: "unavailable" });
  }
  for (const patch of [{ name: "Another" }, { driveType: "personal" }, { shareId: "private" }]) {
    responses.push(() => Response.json({ ...item, parentReference: { ...item.parentReference, ...patch } }));
    await assert.rejects(plan().review(), { code: "unavailable" });
  }
  assert.ok(calls.every(req => req.method === "GET" && !req.url.includes("contentStream")));
});

test("path drift during a read prevents upload, and path drift on the saved item cannot confirm success", async t => {
  const { plan, responses, checks, item, result } = await setup(t, "docx", false);
  const parentReference = { ...item.parentReference, path: "/drive/root:/Another/Notes" };
  responses.push(...checks.slice(0, 2), () => Response.json({ ...item, parentReference }));
  await assert.rejects(plan().review(), { code: "unavailable" });
  responses.push(...checks, () => Response.json({ ...result, parentReference }));
  const p = plan();
  assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
});

test("an earlier approval contract cannot authorize the path-aware operation", async t => {
  const { plan, grant, action, calls } = await setup(t, "docx", true);
  grant.rights = grant.rights.map(r => r.id === action.right.id ? { ...r, revision: "1" } : r);
  assert.throws(() => plan(), { code: "unavailable" });
  assert.equal(calls.length, 2);
});

for (const format of formats) {
  test(format + " root create requires an independent protected root and corroborates sparse metadata by exact ID", async t => {
    const { grant, args, reader, plan, action, responses, checks, calls, result, expected, name, readback } =
      await setup(t, format, true, "business", true);
    assert.equal(action.preflights[0]?.path, "/me/drive/root");
    assert.equal(action.preflights[0]?.operationId, "v1.0:api/driveitem-get.md#GET /me/drive/root");
    const folderAction = changes.find(c => c.right.id === "files." + format + ".create");
    assert.ok(folderAction);
    grant.rights = [...grant.rights, folderAction.right];
    await assert.rejects(folderAction.plan(grant, args, reader).review(), { code: "invalid_arguments" });
    responses.push(...checks, ...checks, () => Response.json({ id: result.id, name, size: expected.length, file: {} }, { status: 201 }), ...readback);
    const review = await plan().review();
    assert.equal(review.fields.find(f => f.label === "Folder path")?.value, "/");
    assert.ok(review.fields.every(f => !["Parent ID", "Version"].includes(f.label)));
    assert.doesNotMatch(JSON.stringify(review), /eTag|cTag|https:/);
    const dispatch = plan();
    assert.deepEqual(await dispatch.review(), review);
    assert.deepEqual(await dispatch.prepare(review, "fixture")(), { status: "Completed" });
    assert.equal(calls.length, 8);
    assert.ok(calls.slice(1, 4).every(req => req.method === "GET" && new URL(req.url).pathname === "/v1.0/me/drive/root"));
    const put = calls[4];
    assert.ok(put);
    assert.equal(put.url, resource + "root:/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=fail");
    assert.ok(!put.headers.has("If-Match"));
    assert.deepEqual(new Uint8Array(await put.arrayBuffer()), expected);
    assert.equal(calls[5]?.method, "GET");
    assert.equal(calls[5]?.url.split("?")[0], resource + "file");
    assert.equal(calls[5]?.redirect, "manual");
  });
}

test("a changed root ID, drive, realm, owner proof or folder reference cannot authorize creation", async t => {
  const { grant, responses, plan, calls } = await setup(t, "docx", true, "business", true);
  for (const delta of [{ id: "another" }, { root: undefined }, { shared: {} }, { remoteItem: {} },
    { parentReference: { driveId: "b!another" } }, { parentReference: { driveId, path: "/drives/b!drive/root:/Nested" } },
    { parentReference: { driveId, id: "nested" } }, { sharepointIds: { ...root.sharepointIds, siteId: tid } }]) {
    responses.push(() => Response.json({ ...root, ...delta }));
    await assert.rejects(plan().review(), { code: "unavailable" });
  }
  grant.rights = grant.rights.filter(r => r.id !== "files.drives.list");
  await assert.rejects(plan().review(), { code: "unavailable" });
  assert.ok(calls.every(req => req.method === "GET"));
});

test("an ordinary folder proof cannot be used for the root action", async t => {
  const { args, grant, reader, calls } = await setup(t, "docx", true);
  const action = rootChanges.find(c => c.right.id === "files.docx.createInRoot");
  assert.ok(action);
  grant.rights = [...grant.rights, action.right];
  await assert.rejects(action.plan(grant, args, reader).review(), { code: "invalid_arguments" });
  assert.equal(calls.length, 2);
});

test("a contradictory create response never authorizes a by-ID GET", async t => {
  const { responses, plan, calls, checks, result } = await setup(t, "docx", true);
  for (const delta of [{ id: "../other" }, { id: "folder" }, { name: "unrelated.docx" }, { shared: {} },
    { parentReference: { driveId: "b!other" } }, { parentReference: { id: "other" } },
    { sharepointIds: { tenantId: siteId } }, { eTag: "*" }, { file: { mimeType: "text/plain" } }]) {
    responses.push(...checks, () => Response.json({ id: result.id, name: result.name, size: result.size, file: {}, ...delta }, { status: 201 }));
    const p = plan();
    assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
    assert.equal(calls.at(-1)?.method, "PUT");
  }
});

test("sparse metadata cannot conceal a changed version, wrong target, alias or a lost confirmation", async t => {
  const { responses, plan, calls, checks, result } = await setup(t, "docx", true);
  for (const delta of [{ id: "another" }, { cTag: "drift" }, { eTag: '"drift"' }, { remoteItem: {} }, { shared: {} },
    { parentReference: { ...result.parentReference, path: "/drive/root:/Moved" } }, undefined]) {
    const before = calls.length;
    responses.push(...checks, () => Response.json({ ...result, sharepointIds: undefined }, { status: 201 }),
      () => delta ? Response.json({ ...result, ...delta }) : Response.redirect("https://example.invalid"));
    const p = plan();
    assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
    assert.deepEqual(calls.slice(before).map(c => c.method), ["GET", "PUT", "GET"]);
  }
});

test("an authenticated root receipt accepts only the site GUID matching all independent location evidence", async t => {
  const { plan, responses, checks, calls, result, stream } = await setup(t, "docx", true, "business", true);
  const parent = { ...result.parentReference, siteId };
  for (const [patch, accepted] of [
    [{}, true],
    [{ parentReference: { ...parent, siteId: "example.sharepoint.com," + siteId + "," + webId } }, true],
    [{ parentReference: { ...parent, siteId: webId } }, false],
    [{ parentReference: { ...parent, siteId: "example.sharepoint.com," + webId + "," + siteId } }, false],
    [{ parentReference: { ...parent, siteId: "https://example.invalid" } }, false],
    [{ parentReference: { ...parent, driveId: "b!other" } }, false],
    [{ parentReference: { ...parent, id: "other" } }, false],
    [{ parentReference: { ...parent, id: undefined } }, false],
    [{ sharepointIds: { ...metadata.sharepointIds, tenantId: siteId } }, false],
    [{ sharepointIds: { ...metadata.sharepointIds, webId: tid } }, false],
    [{ sharepointIds: { ...metadata.sharepointIds, listId: undefined } }, false],
  ] as const) {
    const before = calls.length;
    const receipt = { ...result, parentReference: parent, ...patch };
    responses.push(...checks, () => Response.json(receipt, { status: 201 }),
      ...(accepted ? [() => Response.json(receipt), () => stream(), () => Response.json(receipt)] : []));
    const p = plan();
    assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: accepted ? "Completed" : "Unknown" });
    assert.deepEqual(calls.slice(before).map(c => c.method), accepted ? ["GET", "PUT", "GET", "GET", "GET"] : ["GET", "PUT"]);
  }
});

test("an independently bound metadata read can confirm the site GUID after a sparse 201", async t => {
  const { plan, responses, checks, result, stream } = await setup(t, "pptx", true, "business", true);
  for (const valid of [true, false]) {
    responses.push(...checks, () => Response.json({ id: result.id, name: result.name, size: result.size, file: {} }, { status: 201 }),
      () => Response.json({ ...result, parentReference: { ...result.parentReference, siteId: valid ? siteId : webId } }),
      ...(valid ? [() => stream(), () => Response.json(result)] : []));
    const p = plan();
    assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: valid ? "Completed" : "Unknown" });
  }
});

for (const [format, create] of [["text", false]] as const) {
  test(format + (create ? " root create" : " update") + " binds an unexpanded PUT receipt to one authorized metadata GET", async t => {
    const { plan, grant, responses, checks, calls, result } = await setup(t, format, create, "business", create);
    const parentReference = { ...result.parentReference, siteId };
    const full = { ...result, parentReference };
    const sparse = { ...full, sharepointIds: undefined };
    const status = create ? 201 : 200;
    const authorities: string[] = [];
    grant.dispatch = async (right, prepare) => {
      authorities.push(right);
      return prepare("fixture")();
    };
    async function run(receipt: Response, readback?: Response) {
      const before = calls.length;
      responses.push(...checks, () => receipt);
      if (readback) responses.push(() => readback);
      const p = plan();
      const outcome = await p.prepare(await p.review(), "fixture")();
      const sent = calls.slice(before + checks.length);
      assert.deepEqual(sent.map(c => c.method), readback ? ["PUT", "GET"] : ["PUT"]);
      if (readback) {
        assert.equal(authorities.at(-1), "files.drive.item.get");
        assert.equal(sent[1]?.url.split("?")[0], resource + result.id);
        assert.equal(sent[1]?.redirect, "manual");
        assert.equal(sent[1]?.headers.get("Authorization"), "Bearer fixture");
      }
      return outcome;
    }
    assert.deepEqual(await run(Response.json(sparse, { status }), Response.json(full)), { status: "Completed" });
    const partial = [{ parentReference: { ...parentReference, driveId: undefined } },
      { parentReference: { ...parentReference, id: undefined } }, { eTag: undefined }, { cTag: undefined },
      { file: {} }, { sharepointIds: { ...metadata.sharepointIds, listId: undefined } }];
    for (const patch of partial) {
      const receipt = Response.json({ ...sparse, ...patch }, { status });
      assert.deepEqual(await run(receipt, create ? undefined : Response.json(full)), { status: create ? "Unknown" : "Completed" });
    }
    for (const patch of [{ parentReference: { ...parentReference, siteId: webId } },
      { parentReference: { ...parentReference, driveId: "b!other" } }, { parentReference: { ...parentReference, id: "other" } },
      { parentReference: { ...parentReference, path: "/drive/root:/Moved" } }, { file: { mimeType: "wrong" } },
      { "@odata.etag": '"different"' }, { shared: {} }, { remoteItem: {} }, { sharepointIds: null },
      ...(!create ? [{ id: "another" }, { eTag: metadata.eTag }, { cTag: "content" }] : [])]) {
      assert.deepEqual(await run(Response.json({ ...sparse, ...patch }, { status })), { status: "Unknown" });
    }
    if (!create) {
      const minimum = { id: full.id, name: full.name, size: full.size, file: {} };
      assert.deepEqual(await run(Response.json(full)), { status: "Completed" });
      for (const patch of [{ eTag: metadata.eTag }, { cTag: "content" },
        { parentReference: { ...parentReference, driveId: "b!other" } },
        { parentReference: { ...parentReference, id: "another" } }, { parentReference: { ...parentReference, siteId: webId } },
        { sharepointIds: { ...full.sharepointIds, listId: tid } }]) {
        assert.deepEqual(await run(Response.json({ ...full, ...patch })), { status: "Unknown" });
      }
      for (const patch of [{}, { parentReference: { siteId } }, { sharepointIds: full.sharepointIds },
        { "@odata.etag": full.eTag }, { parentReference: { id: parentReference.id, driveId } }]) {
        assert.deepEqual(await run(Response.json({ ...minimum, ...patch }), Response.json(full)), { status: "Completed" });
      }
      for (const patch of [{ name: "wrong.txt" }, { size: minimum.size + 1 }, { id: "other" }, { file: undefined },
        { parentReference: { name: "other" } }, { parentReference: { siteId: webId } },
        { sharepointIds: { listId: siteId } }, { cTag: "content" }, { cTag: "bad\n" }, { "@odata.etag": metadata.eTag }]) {
        assert.deepEqual(await run(Response.json({ ...minimum, ...patch })), { status: "Unknown" });
      }
      for (const patch of [{ eTag: metadata.eTag }, { cTag: "content" }, { sharepointIds: undefined },
        { parentReference: { ...parentReference, id: "another" } }, { parentReference: { ...parentReference, driveId: "b!different" } }]) {
        assert.deepEqual(await run(Response.json(minimum), Response.json({ ...full, ...patch })), { status: "Unknown" });
      }
      for (const tag of [metadata.eTag, '"drift"', full.eTag]) {
        const receipt = Response.json(minimum, { headers: { etag: tag } });
        assert.deepEqual(await run(receipt, tag === metadata.eTag ? undefined : Response.json(full)),
          { status: tag === full.eTag ? "Completed" : "Unknown" });
      }
      assert.deepEqual(await run(Response.json(minimum), Response.redirect("https://example.invalid")), { status: "Unknown" });
      assert.deepEqual(await run(Response.json(minimum), Response.json(minimum)), { status: "Unknown" });
    }
    for (const patch of [{ eTag: '"changed"' }, { cTag: "other" }, { sharepointIds: undefined },
      { id: "unrelated" }, { size: full.size + 1 }, { file: {} }, { shared: {} }, { "@odata.etag": '"changed"' },
      { parentReference: { ...parentReference, siteId: tid } }, { parentReference: { ...parentReference, id: "other" } },
      ...Object.keys(metadata.sharepointIds).flatMap(key => [undefined, "00000000-0000-0000-0000-000000000008"]
        .map(value => ({ sharepointIds: { ...metadata.sharepointIds, [key]: value } })))]) {
      assert.deepEqual(await run(Response.json(sparse, { status }), Response.json({ ...full, ...patch })), { status: "Unknown" });
    }
    assert.deepEqual(await run(Response.json(sparse, { status }), Response.json(full, { headers: { etag: '"drift"' } })),
      { status: "Unknown" });
    responses.push(...checks, () => {
      grant.rights = grant.rights.filter(r => r.id !== "files.drive.item.get");
      return Response.json(sparse, { status });
    });
    const p = plan();
    assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
    assert.equal(calls.at(-1)?.method, "PUT");
  });
}

test("TXT review binds a bare site GUID to the authenticated root listing before and after content", async t => {
  const { grant, reader, responses, checks, calls, args, item, result, plan } = await setup(t, "text", false);
  const parentReference = { driveId, id: root.id, path: "/drives/b!drive/root:", siteId };
  const file = { ...item, id: "rootFile", parentReference };
  responses.push(() => Response.json({ value: [file] }));
  const listing = await reader.read(grant, rootChildren.right.id, { driveId: args.driveId });
  const input = { ...args, driveItemId: listing.items[0]?.id };
  const meta = () => Response.json(file);
  const content = checks[1];
  assert.ok(content);
  for (const patch of [{ id: "other" }, { eTag: '"changed"' }, { cTag: "changed" }, { "@odata.etag": '"changed"' },
    { shared: {} }, { remoteItem: {} }, { parentReference: { ...parentReference, driveId: "b!other" } },
    { parentReference: { ...parentReference, id: "unrelated" } },
    { parentReference: { ...parentReference, siteId: webId } },
    { parentReference: { ...parentReference, path: "/drives/b!drive/root:/Moved" } },
    { sharepointIds: { ...metadata.sharepointIds, listId: webId } }]) {
    const before = calls.length;
    responses.push(() => Response.json({ ...file, ...patch }));
    await assert.rejects(plan(input).review());
    assert.equal(calls.length, before + 1);
    assert.equal(calls.at(-1)?.url.split("?")[0], resource + file.id);
    responses.push(meta, content, () => Response.json({ ...file, ...patch }));
    await assert.rejects(plan(input).review());
    assert.equal(calls.length, before + 4);
  }
  assert.ok(calls.every(request => request.method === "GET"));
  responses.push(meta, content, meta, () => Response.json({ ...result, id: file.id, parentReference }));
  const p = plan(input);
  const approved = await p.review();
  assert.equal(approved.fields.find(field => field.label === "Folder path")?.value, "/");
  assert.equal(approved.fields.find(field => field.label === "Parent ID")?.value, root.id);
  assert.deepEqual(await p.prepare(approved, "fixture")(), { status: "Completed" });
  assert.equal(calls.at(-1)?.url, resource + "rootFile/content");
  assert.equal(calls.at(-1)?.headers.get("If-Match"), metadata.eTag);
  assert.equal(calls.filter(request => request.method === "PUT").length, 1);
});

test("a nested bare GUID update requires the protected folder chain and a fresh matching parent", async t => {
  const { grant, reader, args, item, plan, responses, calls, checks } = await setup(t, "text", false);
  const first = { ...folder, parentReference: { driveId, siteId, id: root.id, path: "/drives/b!drive/root:" } };
  const parent = { driveId, siteId, id: first.id, path: "/drives/b!drive/root:/Notes", name: first.name };
  const file = { ...item, parentReference: parent };
  responses.push(() => Response.json({ value: [first] }));
  const folders = await reader.read(grant, rootChildren.right.id, { driveId: args.driveId });
  const folderArgs = { driveId: args.driveId, driveItemId: folders.items[0]?.id };
  const child = async (value: typeof file) => {
    responses.push(() => Response.json({ value: [value] }));
    const page = await reader.read(grant, itemChildren.right.id, folderArgs);
    return plan({ ...args, driveItemId: page.items[0]?.id });
  };
  const unbound = await child({ ...file, sharepointIds: { ...metadata.sharepointIds, listId: webId } });
  const count = calls.length;
  await assert.rejects(unbound.review());
  assert.equal(calls.length, count);
  const p = await child(file);
  responses.push(() => Response.json({ ...file, parentReference: { ...parent, id: "elsewhere" } }));
  await assert.rejects(p.review());
  assert.ok(calls.every(request => request.method === "GET" && !request.url.endsWith("contentStream")));
  const content = checks[1];
  assert.ok(content);
  const meta = () => Response.json(file);
  responses.push(meta, content, meta);
  const review = await p.review();
  assert.equal(review.fields.find(field => field.label === "Folder path")?.value, "/Notes");
  assert.equal(review.fields.find(field => field.label === "Parent ID")?.value, first.id);
});

test("only six typed root actions are eligible and each pins its own metadata and content checks", () => {
  assert.equal(homeChanges.length, 6);
  for (const action of homeChanges) {
    assert.ok(!changes.includes(action) && isChangeContract(action));
    const p = JSON.parse(action.transport.preconditions);
    const create = action.operation.op.endsWith(".createInRoot");
    assert.equal(action.right.revision, create ? "5" : "6");
    assert.ok(p.homeRoot && p.verifySaved.exactBytes && p.verifySaved.repeatMetadata && p.verifySaved.requireCaller);
    assert.deepEqual(p.consumes.driveItemId.from, create ? ["files.drive.root.get"] : ["files.drive.root.children.list", "files.drive.root.byName.get"]);
    assert.deepEqual(action.requiresRights, ["files.drive.root.get", "files.drive.item.get",
      p.format === "text" ? "files.textRange" : "files.document." + p.format]);
    assert.deepEqual(action.preflights.map(step => step.path), ["/me/drive/root",
      ...(create ? [] : ["/drives/{drive-id}/items/{driveItem-id}", "/drives/{drive-id}/items/{driveItem-id}/contentStream"])]);
  }
});

for (const format of formats) for (const create of [true, false]) {
  test(format + " home " + (create ? "create" : "replace") + " binds the approved stream and exact saved bytes", async t => {
    const { plan, grant, responses, checks, result, calls, expected, readback, stream } = await setup(t, format, create, "business", true);
    const status = create ? 201 : 200;
    const authorities: string[] = [];
    grant.dispatch = async (right, prepare) => {
      authorities.push(right);
      return prepare("fixture")();
    };
    const minimal = { id: result.id, name: result.name, size: result.size, file: {} };
    for (const receipt of [result, { ...result, sharepointIds: undefined }, minimal]) {
      const before = calls.length;
      responses.push(...checks, ...checks, () => Response.json(receipt, { status }), ...readback);
      const review = await plan().review();
      assert.doesNotMatch(JSON.stringify(review), /b!drive|00000000-|@microsoft|v1"|downloadUrl/);
      const p = plan();
      assert.deepEqual(await p.review(), review);
      const start = p.prepare(review, "fixture");
      assert.deepEqual(await start(), { status: "Completed" });
      await assert.rejects(start());
      const post = calls.slice(before + 2 * checks.length);
      assert.deepEqual(post.map(req => req.method), ["PUT", "GET", "GET", "GET"]);
      assert.equal(post[0]?.headers.get("If-Match"), create ? null : metadata.eTag);
      assert.deepEqual(new Uint8Array(await post[0]!.arrayBuffer()), expected);
      assert.equal(post[1]?.url, post[3]?.url);
      assert.equal(post[1]?.url.split("?")[0], resource + result.id);
      assert.equal(post[2]?.url, "https://graph.microsoft.com/beta/drives/b!drive/items/file/contentStream");
      assert.equal(post[2]?.headers.get("Range"), format === "text" ? "bytes=0-" + (expected.length - 1) : null);
      assert.deepEqual(authorities.slice(-3), ["files.drive.item.get",
        format === "text" ? "files.textRange" : "files.document." + format, "files.drive.item.get"]);
    }
    const wrong = expected.slice();
    wrong[0] = (wrong[0] ?? 0) ^ 1;
    const moved = { ...result, parentReference: { ...result.parentReference, path: "/drives/b!drive/root:/Nested" } };
    for (const [receipt, after] of [
      [moved, []], [{ ...result, parentReference: { ...result.parentReference, name: "Nested" } }, []],
      [{ ...result, lastModifiedBy: {} }, []], [{ ...result, shared: {} }, []],
      [minimal, [() => Response.json(moved)]],
      [minimal, [() => Response.json({ ...result, createdBy: {} })]],
      [result, [() => Response.json({ ...result, eTag: '"changed"' })]],
      [minimal, [() => Response.json(result), () => stream(wrong)]],
      [minimal, [() => Response.json(result), () => stream(), () => Response.json({ ...result, cTag: "drift" })]],
    ] as const) {
      const before = calls.length;
      responses.push(...checks, () => Response.json(receipt, { status }), ...after);
      const p = plan();
      assert.deepEqual(await p.prepare(await p.review(), "fixture")(), { status: "Unknown" });
      assert.deepEqual(calls.slice(before + checks.length).map(c => c.method), ["PUT", ...after.map(() => "GET")]);
    }
    responses.push(...checks, () => new Response(null, { status: create ? 409 : 412 }));
    const conflict = plan();
    assert.deepEqual(await conflict.prepare(await conflict.review(), "fixture")(), { status: "Rejected", conflict: true });
    assert.equal(calls.at(-1)?.method, "PUT");
    responses.push(...checks, () => Response.json(result, { status }), () => {
      grant.rights = grant.rights.filter(r => r.id !== "files.drive.root.get");
      return Response.json(result);
    });
    const revoked = plan();
    assert.deepEqual(await revoked.prepare(await revoked.review(), "fixture")(), { status: "Unknown" });
    assert.equal(calls.at(-1)?.url.split("?")[0], resource + result.id);
  });
}

test("home writes reject nested references and contradictory root or file evidence before content", async t => {
  const { grant, reader, args, responses, calls, item, plan } = await setup(t, "docx", false, "business", true);
  const first = { ...folder, parentReference: { driveId, siteId, id: root.id, path: "/drives/b!drive/root:" } };
  const child = { ...item, parentReference: { driveId, siteId, id: first.id, path: "/drives/b!drive/root:/Notes" } };
  responses.push(() => Response.json({ value: [first] }), () => Response.json({ value: [child] }));
  const folders = await reader.read(grant, rootChildren.right.id, { driveId: args.driveId });
  const children = await reader.read(grant, itemChildren.right.id, { driveId: args.driveId, driveItemId: folders.items[0]?.id });
  const create = rootChanges.find(c => c.operation.op === "files.docx.createInRoot");
  assert.ok(create);
  grant.rights = [...grant.rights, create.right];
  const count = calls.length;
  for (const driveItemId of [folders.items[0]?.id, children.items[0]?.id]) {
    await assert.rejects(plan({ ...args, driveItemId }).review());
    await assert.rejects(create.plan(grant, { driveId: args.driveId, driveItemId, name: "New.docx", text }, reader).review());
  }
  assert.equal(calls.length, count);
  for (const patch of [{ parentReference: child.parentReference }, { createdBy: {} }, { lastModifiedBy: {} },
    { parentReference: { ...item.parentReference, name: "Nested" } }, { cTag: "changed" },
    { sharepointIds: { ...metadata.sharepointIds, listId: tid } }, { eTag: '"changed"' }]) {
    responses.push(() => Response.json(root), () => Response.json({ ...item, ...patch }));
    await assert.rejects(plan().review());
  }
  assert.ok(calls.every(req => req.method === "GET" && !req.url.endsWith("contentStream")));
});

for (const format of formats) for (const create of [true, false]) {
  test(format + " home " + (create ? "create" : "replace") + " never retries an unexpected or lost PUT response", async t => {
    // Each case has a new grant and quota store so a 429 cannot mask a later dispatch.
    for (const status of [create ? 200 : 201, 423, 429, 503, "lost"] as const) {
      await t.test(String(status), async t => {
        const { plan, responses, checks, result, calls, grant } = await setup(t, format, create, "business", true);
        responses.push(...checks, () => {
          if (status === "lost") throw new Error("connection lost after dispatch");
          return Response.json(result, { status });
        });
        const p = plan();
        const approved = await p.review();
        const before = calls.length;
        const outcome = await grant.dispatch(p.right, bearer => p.prepare(approved, bearer));
        assert.deepEqual(outcome, { status: status === 429 ? "Rejected" : "Unknown" });
        assert.deepEqual(calls.slice(before).map(req => req.method), ["PUT"]);
        assert.equal(calls.at(-1)?.headers.get("Authorization"), "Bearer fixture");
        assert.throws(() => p.prepare(approved, "fixture"));
      });
    }
  });
}

test("home verification rechecks the live grant after each ancillary GET is prepared", async t => {
  for (const stop of [1, 2, 3]) await t.test("withdraw before read " + stop, async t => {
    const { plan, grant, responses, checks, result, calls, readback } = await setup(t, "docx", false, "business", true);
    responses.push(...checks, () => Response.json(result), ...readback);
    const p = plan();
    const approved = await p.review();
    const before = calls.length;
    let live = true;
    const reads: string[] = [];
    grant.recheck = () => { if (!live) throw new Error("grant withdrawn"); };
    grant.dispatch = async (right, prepare) => {
      const start = prepare("fixture");
      if (right !== p.right) {
        reads.push(right);
        if (reads.length === stop) live = false;
      }
      return start();
    };
    const outcome = await grant.dispatch(p.right, bearer => p.prepare(approved, bearer));
    assert.deepEqual(outcome, { status: "Unknown" });
    assert.deepEqual(reads, ["files.drive.item.get", "files.document.docx", "files.drive.item.get"].slice(0, stop));
    assert.deepEqual(calls.slice(before).map(req => req.method), ["PUT", "GET", "GET"].slice(0, stop));
  });
});

for (const format of formats) test(format + " exact root lookup supports a targeted read and edit with no listing grant", async t => {
  const { args, reader, grant, checks, responses, plan, result, calls, readback, name } =
    await setup(t, format, false, "business", true, true);
  const refs = { driveId: args.driveId, driveItemId: args.driveItemId };
  assert.match(String(refs.driveItemId), /^ref_/);
  assert.equal(new URL(calls[2]!.url).pathname, "/v1.0/drives/b!drive/root:/" + encodeURIComponent(name));
  responses.push(...checks.slice(1, 2), ...checks.slice(1), ...checks, ...checks, () => Response.json(result), ...readback);
  const page = await reader.read(grant, itemGet.right.id, refs);
  assert.deepEqual(page.items, [{ id: refs.driveItemId, name, size: page.items[0]?.size }]);
  const content = format === "text" ? await reader.read(grant, textRange.right.id, { ...refs, offset: 0, length: page.items[0]?.size }) :
    await reader.read(grant, "files.document." + format, refs);
  assert.ok(content.complete);
  const approved = await plan().review();
  const p = plan();
  assert.deepEqual(await p.review(), approved);
  assert.deepEqual(await grant.dispatch(p.right, token => p.prepare(approved, token)), { status: "Completed" });
  assert.equal(responses.length, 0);
  assert.equal(calls.filter(req => req.method === "PUT").length, 1);
  assert.ok(calls.every(req => req.headers.get("Authorization") === "Bearer fixture" && req.redirect === "manual" &&
    !/children|search|workbook/i.test(req.url)));
});

test("exact lookup rejects missing root authority, aliases and contradictory business evidence", async t => {
  const { lookup, file, grant, reader, calls, responses, args } = await setup(t, "docx", false, "business", true, true);
  const get = (input: unknown) => reader.read(grant, rootByName.right.id, input);
  const before = calls.length;
  for (const override of [{ driveId }, { driveItemId: root.id }, { driveItemId: args.driveItemId },
    { name: "A/B.docx" }, { name: "%2e%2e.docx" }, { name: "foo.docx", path: "/root:" }]) {
    await assert.rejects(get({ ...lookup, ...override }), { message: "invalid_arguments" });
  }
  assert.equal(calls.length, before);
  const parent = file.parentReference;
  const realm = file.sharepointIds;
  for (const override of [{ id: root.id }, { id: "x/y" }, { value: [file] }, { name: file.name.toLowerCase() }, { shared: {} }, { remoteItem: {} },
    { folder: {} }, { file: { mimeType: "text/plain" } }, { sharepointIds: null }, { cTag: null }, { eTag: null }, { root: {} },
    ...[{ id: "elsewhere" }, { driveId: "b!other" }, { driveType: "personal" }, { siteId: listId },
      { path: "/drives/b!drive/root:/nested" }, { shareId: "shared" }].map(p => ({ parentReference: { ...parent, ...p } })),
    ...[{ siteId: listId }, { tenantId: siteId }, { webId: siteId }, { listId: webId }].map(p => ({ sharepointIds: { ...realm, ...p } }))]) {
    responses.push(() => Response.json({ ...file, ...override }));
    await assert.rejects(get(lookup), { message: "provider_error" });
  }
  const count = calls.length;
  grant.rights = grant.rights.filter(r => r.id !== driveRootGet.right.id);
  await assert.rejects(get(lookup), { message: "unavailable" });
  assert.equal(calls.length, count);
});

test("exact file references require their original read grants and a matching version on each use", async t => {
  const { reader, responses, grant, file, args, calls, plan } = await setup(t, "docx", false, "business", true, true);
  const refs = { driveId: args.driveId, driveItemId: args.driveItemId };
  for (const right of [itemGet.right.id, "files.document.docx"]) {
    for (const drift of [{ id: "other" }, { eTag: '"other"' }, { shared: {} }, { name: file.name.toLowerCase() },
      { parentReference: { ...file.parentReference, id: "moved" } }]) {
      responses.push(() => Response.json({ ...file, ...drift }));
      await assert.rejects(reader.read(grant, right, refs), { message: "provider_error" });
    }
  }
  const count = calls.length;
  grant.rights = [...grant.rights, itemChildren.right, itemVersions.right];
  for (const right of [itemChildren.right, itemVersions.right]) {
    await assert.rejects(reader.read(grant, right.id, refs), { message: "invalid_arguments" });
  }
  const saved = grant.rights;
  for (const id of [rootByName.right.id, driveRootGet.right.id, itemGet.right.id]) {
    grant.rights = saved.filter(r => r.id !== id);
    await assert.rejects(reader.read(grant, itemGet.right.id, refs), { message: "unavailable" });
    await assert.rejects(async () => plan().review(), { message: "unavailable" });
  }
  grant.rights = saved.map(r => r.id === itemGet.right.id ? { ...r, revision: "1" } : r);
  await assert.rejects(reader.read(grant, itemGet.right.id, refs), { message: "unavailable" });
  assert.equal(calls.length, count);
});

test("XLSX creation approves each literal, root and exact bytes, with no replacement or folder operation", async t => {
  const { action, plan, calls, responses, checks, readback, expected, result, name } = await setup(t, "xlsx", true, "business", true);
  assert.ok(isChangeContract(action) && action.requiresProof);
  assert.ok(![...changes, ...homeChanges].some(c => c.right.id === action.right.id));
  assert.deepEqual(action.requiresRights, ["files.drive.root.get", "files.drive.item.get", "files.document.xlsx"]);
  assert.deepEqual(action.right.scopes, ["Files.ReadWrite"]);
  assert.equal(action.operation.op, "files.xlsx.createInRoot");
  assert.equal(JSON.parse(action.transport.preconditions).guard, "fail");
  assert.equal(JSON.parse(action.transport.preconditions).formulas, false);
  responses.push(...checks, ...checks, () => Response.json({ id: result.id, name, size: expected.length, file: {} }, { status: 201 }), ...readback);
  const proposal = await plan().review();
  assert.deepEqual(Object.fromEntries(proposal.fields.map(f => [f.label, f.value])), {
    "Folder path": "/", "New file": name, "New size in bytes": String(expected.length), "New SHA-256": hash(expected),
    "Data cells": 'Data!A1 = "Alpha"\nData!B1 = 7\nData!A2 = "Beta"\nData!B2 = 12',
  });
  const execution = plan();
  assert.deepEqual(await execution.review(), proposal);
  assert.deepEqual(await execution.prepare(proposal, "fixture")(), { status: "Completed" });
  const put = calls[4];
  assert.ok(put);
  assert.equal(put.url, resource + "root:/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=fail");
  assert.equal(put.method, "PUT");
  assert.equal(put.redirect, "manual");
  assert.equal(put.headers.get("If-Match"), null);
  assert.deepEqual(new Uint8Array(await put.arrayBuffer()), expected);
  assert.equal(calls[6]?.headers.get("Accept"), mime.xlsx);
  assert.deepEqual(calls.map(c => c.method), ["GET", "GET", "GET", "GET", "PUT", "GET", "GET", "GET"]);
  assert.throws(() => execution.prepare(proposal, "fixture"));
});

test("XLSX literal and destination validation precedes I/O, with no upload after approval drift", async t => {
  const { plan, args, calls, responses, checks, grant } = await setup(t, "xlsx", true, "business", true);
  for (const patch of [{ name: "file.xlsm" }, { name: "../Data.xlsx" }, { text: "Draft" }, { rows: [["=A1"]] },
    { rows: [[]] }, { rows: [[{ formula: "1+1" }]] }, { rows: [[null]] }, { overwrite: true }]) {
    assert.throws(() => plan({ ...args, ...patch }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 2);
  responses.push(...checks, ...checks);
  const approved = await plan().review();
  const modified = plan({ ...args, rows: [["Alpha", "7"], ["Beta", 12]] });
  const changed = await modified.review();
  assert.notDeepEqual(approved.fields, changed.fields);
  assert.throws(() => modified.prepare(approved, "fixture"));
  grant.rights = grant.rights.filter(r => r.id !== "files.document.xlsx");
  assert.throws(() => plan(), { code: "unavailable" });
  assert.ok(calls.every(req => req.method === "GET"));
});

test("XLSX refuses conflicts, replacement responses, changed owners and corrupt readbacks without retry", async t => {
  const { plan, calls, responses, checks, result, stream } = await setup(t, "xlsx", true, "business", true);
  for (const status of [409, 412, 200]) {
    responses.push(...checks, () => Response.json(result, { status }));
    const execution = plan();
    assert.deepEqual(await execution.prepare(await execution.review(), "fixture")(),
      status === 200 ? { status: "Unknown" } : { status: "Rejected", conflict: true });
  }
  for (const changed of ["owner", "bytes", "version"]) {
    responses.push(...checks, () => Response.json(result, { status: 201 }),
      () => Response.json(changed === "owner" ? { ...result, createdBy: {} } : result));
    if (changed !== "owner") responses.push(() => stream(changed === "bytes" ? createWorkbook([["changed"]]) : undefined));
    if (changed === "version") responses.push(() => Response.json({ ...result, cTag: "changed" }));
    const execution = plan();
    assert.deepEqual(await execution.prepare(await execution.review(), "fixture")(), { status: "Unknown" });
    assert.equal(responses.length, 0);
  }
  assert.equal(calls.filter(req => req.method === "PUT").length, 6);
});

test("XLSX creation refuses ordinary folders, raw IDs, changed root evidence and withdrawn rights", async t => {
  const folderSetup = await setup(t, "docx", true);
  folderSetup.grant.rights = [...folderSetup.grant.rights, createRootWorkbook.right];
  const input = { driveId: folderSetup.args.driveId, driveItemId: folderSetup.args.driveItemId, name: "Data.xlsx", rows };
  await assert.rejects(createRootWorkbook.plan(folderSetup.grant, input, folderSetup.reader).review(), { code: "invalid_arguments" });
  assert.ok(folderSetup.calls.every(req => req.method === "GET"));
  const { plan, calls, args, responses, checks, grant } = await setup(t, "xlsx", true, "business", true);
  assert.throws(() => plan({ ...args, driveItemId: root.id }), { code: "invalid_arguments" });
  for (const patch of [{ shared: {} }, { id: "different" }, { sharepointIds: { ...root.sharepointIds, tenantId: webId } }]) {
    responses.push(() => Response.json({ ...root, ...patch }));
    await assert.rejects(plan().review(), { code: "unavailable" });
  }
  responses.push(...checks);
  const prepared = plan();
  const approved = await prepared.review();
  grant.rights = grant.rights.filter(r => r.id !== "files.drive.root.get");
  assert.throws(() => prepared.prepare(approved, "fixture"), { code: "unavailable" });
  assert.ok(calls.every(req => req.method === "GET"));
});

async function copyFixture(t: TestContext) {
  const fixture = await setup(t, "text", false, "business", true, true);
  const { grant, reader, lookup, args, before, result, stream } = fixture;
  grant.rights = [...grant.rights.filter(r => r.effect === "read"), copyRootText.right];
  const target = { ...result, id: "newFile", name: "Copied note.txt", size: before.length };
  const input = { driveId: lookup.driveId, driveItemId: lookup.driveItemId, sourceItemId: args.driveItemId, name: target.name };
  const receipt = () => Response.json(target, { status: 201 });
  const readback = [() => Response.json(target), () => stream(before), () => Response.json(target)];
  return { ...fixture, target, input, receipt, readback,
    plan: (value: unknown = input) => copyRootText.plan(grant, value, reader) };
}

test("text copy binds separate root and source proofs to a new name and the approved saved bytes", async t => {
  const { grant, plan, checks, responses, calls, before, file, target, receipt, readback } = await copyFixture(t);
  assert.ok(isChangeContract(copyRootText));
  assert.ok(!homeChanges.some(c => c.operation.op === copyRootText.operation.op));
  assert.deepEqual(copyRootText.requiresRights, ["files.drive.root.get", "files.drive.item.get", "files.textRange"]);
  assert.ok(grant.rights.every(r => r.effect === "read" || r === copyRootText.right));
  assert.deepEqual(copyRootText.preflights.map(p => [p.version, p.method, p.path]), [
    ["v1.0", "GET", "/me/drive/root"],
    ["v1.0", "GET", "/drives/{drive-id}/items/{driveItem-id}"],
    ["beta", "GET", "/drives/{drive-id}/items/{driveItem-id}/contentStream"],
  ]);
  const conditions = JSON.parse(copyRootText.transport.preconditions);
  assert.equal(conditions.guard, "fail");
  assert.equal(conditions.copySnapshot.requireReceiptVersion, true);
  responses.push(...checks, ...checks, receipt, ...readback);
  const approved = await plan().review();
  const fields = Object.fromEntries(approved.fields.map(f => [f.label, f.value]));
  assert.equal(fields["Source file"], file.name);
  assert.equal(fields["New file"], target.name);
  assert.equal(fields["Folder path"], "/");
  assert.equal(fields["Current SHA-256"], hash(before));
  assert.equal(fields["New SHA-256"], hash(before));
  assert.equal(fields["Copied text (JSON)"], '"\\uFEFFDraft note\\r\\n"');
  assert.doesNotMatch(JSON.stringify(approved), /https:|downloadUrl|hidden|ref_/);
  const execution = plan();
  assert.deepEqual(await execution.review(), approved);
  assert.deepEqual(await execution.prepare(approved, "fixture")(), { status: "Completed" });
  assert.equal(calls.length, 15);
  const put = calls[11];
  assert.ok(put);
  assert.equal(put.url, resource + "root:/Copied%20note.txt:/content?@microsoft.graph.conflictBehavior=fail");
  assert.equal(put.method, "PUT");
  assert.equal(put.headers.get("Content-Type"), "text/plain");
  assert.equal(put.headers.get("If-Match"), null);
  assert.deepEqual(new Uint8Array(await put.arrayBuffer()), before);
  assert.deepEqual(calls.slice(12).map(req => req.url.split("?")[0]), [
    resource + target.id, resource.replace("/v1.0/", "/beta/") + target.id + "/contentStream", resource + target.id,
  ]);
  for (const req of calls) {
    assert.equal(req.redirect, "manual");
    assert.equal(new URL(req.url).origin, "https://graph.microsoft.com");
    assert.ok(!req.url.endsWith("/copy"));
    if (req !== put) assert.equal(req.method, "GET");
  }
  assert.throws(() => execution.prepare(approved, "fixture"));
});

test("text copy rejects raw, misbound, same-name, moved, unowned and unapproved sources", async t => {
  const { plan, input, checks, file, responses, calls, grant, before, stream } = await copyFixture(t);
  for (const patch of [{ sourceItemId: file.id }, { driveItemId: root.id }, { overwrite: true }, { name: "other.docx" },
    { name: "../else.txt" }, { name: "Other.txt", text: "injected" }, { sourceItemId: undefined }]) {
    assert.throws(() => plan({ ...input, ...patch }), { code: "invalid_arguments" });
  }
  await assert.rejects(plan({ ...input, sourceItemId: input.driveItemId }).review());
  await assert.rejects(plan({ ...input, driveItemId: input.sourceItemId }).review());
  assert.equal(calls.length, 3);
  responses.push(...checks.slice(0, 2));
  await assert.rejects(plan({ ...input, name: "FIRST NOTE.txt" }).review());
  for (const patch of [{ id: "alias" }, { remoteItem: {} }, { folder: {} }, { shared: {} }, { createdBy: {} },
    { lastModifiedBy: {} }, { file: { mimeType: "application/octet-stream" } }, { eTag: undefined }, { cTag: "changed" },
    { parentReference: { ...file.parentReference, id: "elsewhere" } },
    { parentReference: { ...file.parentReference, path: "/drives/b!drive/root:/Nested" } }]) {
    responses.push(() => Response.json(root), () => Response.json({ ...file, ...patch }));
    await assert.rejects(plan().review());
    assert.equal(responses.length, 0);
  }
  responses.push(...checks.slice(0, 3), () => Response.json({ ...file, eTag: '"new"' }));
  await assert.rejects(plan().review());
  for (const byte of [0, 255]) {
    const bad = before.slice();
    bad[4] = byte;
    responses.push(...checks.slice(0, 2), () => stream(bad), ...checks.slice(3));
    await assert.rejects(plan().review());
  }
  const changed = before.slice();
  changed[4] = 97;
  responses.push(...checks, ...checks.slice(0, 2), () => stream(changed), ...checks.slice(3));
  const approved = await plan().review();
  const fresh = plan();
  assert.notDeepEqual(await fresh.review(), approved);
  assert.throws(() => fresh.prepare(approved, "fixture"));
  responses.push(...checks);
  const pending = plan();
  const reviewed = await pending.review();
  grant.rights = grant.rights.filter(r => r.id !== textRange.right.id);
  assert.throws(() => pending.prepare(reviewed, "fixture"));
  assert.throws(() => plan());
  assert.ok(calls.every(req => req.method === "GET"));
});

test("text copy requires a distinct target identity and receipt versions, never an async monitor or retry", async t => {
  const { plan, checks, target, file, responses, calls } = await copyFixture(t);
  const location = "https://fixture.invalid/monitor?private";
  for (const response of [
    () => new Response(null, { status: 202, headers: { Location: location } }),
    () => new Response(null, { status: 202 }),
    () => Response.redirect(location),
    () => Response.json(target, { status: 201, headers: { Location: location } }),
    () => Response.json(target, { status: 200 }),
    ...[{ id: file.id }, { id: file.id.toUpperCase() }, { id: root.id }, { eTag: undefined }, { eTag: 'W/"weak"' },
      { cTag: undefined }, { name: file.name }, { shared: {} }, { lastModifiedBy: {} }].map(patch =>
      () => Response.json({ ...target, ...patch }, { status: 201 })),
  ]) {
    const start = calls.length;
    responses.push(...checks, response);
    const execute = plan();
    assert.deepEqual(await execute.prepare(await execute.review(), "fixture")(), { status: "Unknown" });
    assert.deepEqual(calls.slice(start).map(r => r.method), ["GET", "GET", "GET", "GET", "PUT"]);
    assert.ok(calls.every(req => req.url.startsWith("https://graph.microsoft.com/")));
  }
  for (const status of [409, 412]) {
    responses.push(...checks, () => new Response(null, { status }));
    const execute = plan();
    assert.deepEqual(await execute.prepare(await execute.review(), "fixture")(), { status: "Rejected", conflict: true });
    assert.equal(calls.at(-1)?.method, "PUT");
  }
});

test("text copy confirms both metadata reads and the exact target bytes, including after receipt loss", async t => {
  const { plan, checks, target, responses, calls, before, receipt, readback, stream } = await copyFixture(t);
  const corrupt = before.slice();
  corrupt[4] = 0;
  for (const sequence of [
    [() => { throw Error("lost"); }],
    [receipt, () => Response.json({ ...target, createdBy: {} })],
    [receipt, () => Response.json({ ...target, cTag: "other" })],
    [receipt, ...readback.slice(0, 1), () => stream(corrupt)],
    [receipt, ...readback.slice(0, 2), () => Response.json({ ...target, eTag: '"other"' })],
  ]) {
    const start = calls.length;
    responses.push(...checks, ...sequence);
    const execute = plan();
    assert.deepEqual(await execute.prepare(await execute.review(), "fixture")(), { status: "Unknown" });
    assert.equal(calls.slice(start).filter(r => r.method === "PUT").length, 1);
    assert.equal(responses.length, 0);
  }
});
