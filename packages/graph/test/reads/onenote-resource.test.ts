import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { noteResourceSpec } from "../../src/onenote-resource.ts";
import { reads, resourceReads } from "../../src/reads/onenote.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const root = "https://graph.microsoft.com/v1.0/me/onenote/";
const ref = root + "resources/0-abc!1-book!456/$value";
const attachment = '<object data="' + ref + '" data-attachment="Plan.txt" type="text/plain" />';
const image = '<img src="' + ref + '" data-src-type="image/jpeg" data-fullres-src="' + ref + '" data-fullres-src-type="image/jpeg" />';
const date = "2026-10-11T03:00:00Z";
const document = (body: string) => new Response('<!DOCTYPE html><html><head><title>Private</title></head><body><div>' +
  body + "</div></body></html>", { headers: { "Content-Type": "text/html; charset=utf-8" } });
const plain = (text = "Trips & notes\n旅") => new Response(text, { headers: { "Content-Type": "text/plain" } });
const photo = (bytes: Uint8Array) => new Response(new Uint8Array(bytes), { headers: { "Content-Type": "image/jpeg" } });

async function fixture(t: TestContext, shared = false) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const all = [...reads, ...resourceReads];
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) { const key = crypto.randomUUID(); records.set(key, data); return key; },
    async get(_, key) { return records.get(key); },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, all);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: all.map(r => r.right),
    recheck() {}, async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const next = replies.shift();
    assert.ok(next);
    return next;
  });
  const notebook = { id: "1-book", displayName: "Travel", isShared: true, isDefault: false, userRole: shared ? "Reader" : "Owner" };
  const section = { id: "1-section", displayName: "Plans", isDefault: true, parentNotebook: notebook };
  const page = { id: "1-page", title: "Madrid", lastModifiedDateTime: date, parentNotebook: notebook, parentSection: section };
  const op = shared ? "onenote.sharedResource" : "onenote.resource";
  async function list(op: string, args: object, row: object) {
    replies.push(Response.json({ value: [row] }));
    const id = (await reader.read(grant, op, args)).items[0]?.id;
    assert.equal(typeof id, "string");
    return id;
  }
  const notebookId = await list(shared ? "onenote.sharedNotebooks" : "onenote.notebooks", {}, notebook);
  const sectionId = await list(shared ? "onenote.sharedNotebookSections" : "onenote.notebookSections", { notebookId }, section);
  const pageId = await list(shared ? "onenote.sharedPages" : "onenote.pages", { sectionId }, page);
  calls.length = 0;
  const args = { notebookId, sectionId, pageId, index: 1, image: false };
  const run = (changes: object = {}, actor = grant, name = op) => reader.read(actor, name, { ...args, ...changes });
  return { calls, replies, run, grant, op, page, notebook, list };
}

test("the resource compiler keeps two disjoint scoped choices and a closed argument and output shape", () => {
  for (const contract of resourceReads) {
    const shared = contract.right.id === "onenote.sharedResource";
    assert.deepEqual(contract.right.scopes, [shared ? "Notes.Read.All" : "Notes.Read"]);
    assert.ok(!reads.includes(contract));
    const spec = noteResourceSpec(shared);
    const base = {
      ...spec, method: "GET", effect: "read", version: "v1.0", target: "me", source: "OneNote", revision: "1",
      topic: "onenote.pages", label: contract.operation.label, description: "Read a file.", terms: "file", paging: "single",
      example: { notebookId: "book", sectionId: "section", pageId: "page", index: 1, image: false },
    } as const;
    for (const change of [
      { scope: "Notes.ReadWrite" }, { path: "/me/onenote/pages/{onenotePage-id}/content" }, { binary: undefined },
      { args: { ...spec.args, url: "text" as const } }, { fields: { ...spec.fields, contentUrl: "string" as const } },
      { consumes: noteResourceSpec(!shared).consumes }, { consumes: { ...spec.consumes, sectionId: spec.consumes.pageId } },
    ]) assert.throws(() => defineRead({ ...base, ...change }));
  }
});

for (const shared of [false, true]) {
  test("a protected " + (shared ? "shared" : "owner") + " page supplies only the selected attachment, with fresh role and location checks", async t => {
    const { calls, replies, run, page, grant, op } = await fixture(t, shared);
    grant.rights = grant.rights.filter(r => !["onenote.text", "onenote.sharedText"].includes(r.id));
    replies.push(Response.json(page), document(image + attachment), plain(), Response.json(page));
    assert.deepEqual((await run({ index: 2 })).items, [{ mediaType: "text/plain", text: "Trips & notes\n旅", base64: "" }]);
    const lookup = root + "pages/1-page?%24select=id%2ClastModifiedDateTime&%24expand=parentNotebook%2CparentSection";
    assert.deepEqual(calls.map(r => r.url), [lookup, root + "pages/1-page/content", root + "resources/0-abc!1-book!456/content", lookup]);
    assert.ok(calls.every(r => r.method === "GET" && r.redirect === "manual" && !r.body));
    assert.deepEqual(calls.map(r => r.headers.get("Accept")), ["application/json", "text/html", "text/plain", "application/json"]);
    calls.length = 0;
    const other = shared ? "onenote.resource" : "onenote.sharedResource";
    await assert.rejects(run({}, grant, other));
    await assert.rejects(run({}, { ...grant, identity: { ...grant.identity, tid: "other" } }));
    await assert.rejects(run({}, { ...grant, identity: { ...grant.identity, oid: "other" } }));
    for (const id of [op, shared ? "onenote.sharedNotebooks" : "onenote.notebooks"]) {
      await assert.rejects(run({}, { ...grant, rights: grant.rights.filter(r => r.id !== id) }));
    }
    for (const changes of [{ index: 0 }, { index: 11 }, { index: 1.1 }, { image: "yes" }, { pageId: page.id },
      { url: ref }, { resourceId: "1-resource" }, { siteId: "site" }]) await assert.rejects(run(changes));
    assert.equal(calls.length, 0);
  });

  test("an invalid or changed " + (shared ? "shared" : "owner") + " page blocks release", async t => {
    const { calls, replies, run, page, notebook } = await fixture(t, shared);
    for (const bad of [{ "@removed": {} }, { id: "other" }, { parentSection: { id: "other" } }, { parentNotebook: { ...notebook, id: "other" } },
      { parentNotebook: { ...notebook, userRole: shared ? "Owner" : "Reader" } },
      { parentNotebook: { ...notebook, isShared: shared ? false : null } }, { lastModifiedDateTime: null }]) {
      replies.push(Response.json({ ...page, ...bad }));
      await assert.rejects(run());
      assert.equal(calls.splice(0).length, 1);
    }
    for (const changed of [{ lastModifiedDateTime: "2026-10-13T03:00:00Z" },
      { parentNotebook: { ...notebook, userRole: "Contributor" } }]) {
      replies.push(Response.json(page), document(attachment), plain(), Response.json({ ...page, ...changed }));
      await assert.rejects(run());
      assert.equal(calls.splice(0).length, 4);
    }
  });
}

test("links and markup cannot introduce another Graph selector, host, query, hidden element, or file type", async t => {
  const { run, calls, page, replies } = await fixture(t);
  const urls = [ref + "?token=hidden", ref.replace("/me/", "/users/other/"), ref.replace("/me/", "/sites/site/"),
    ref.replace("/me/", "/groups/group/"), ref.replace("graph.microsoft.com", "graph.microsoft.com.invalid"),
    ref.replace("v1.0", "beta"), ref.replace("0-abc", "%2F"), ref.replace("0-abc", ".."), ref.replace("0-abc", "x/y"),
    ref.replace("/$value", "/content"), ref.replace("g", "&#103;"), ref.replace("!", "&#33;"),
    ref.replace("https", "http"), ref.replace("/$value", "/preview"), "name:part"];
  for (const body of [...urls.map(url => attachment.replace(ref, url)), image, attachment.replace("Plan.txt", "Plan.exe.txt"),
    "<textarea />" + attachment, "<noscript />" + attachment, "<title />" + attachment,
    attachment.replace("<object", '<object data-render-src="other"'), attachment.replace("/>", ">fallback</object>"),
    attachment.replace("text/plain", "text/html"), "<script>" + attachment + "</script>", '<div hidden="true">' + attachment + "</div>",
    '<div style="display:none">' + attachment + "</div>", "<a href='" + ref + "'>link</a>", "<object>", "x".repeat(65_536)]) {
    replies.push(Response.json(page), document(body));
    await assert.rejects(run());
    assert.equal(calls.splice(0).length, 2);
  }
});

test("JPEG validation, byte bounds, media type, UTF-8, redirects and text exclusions apply before release", async t => {
  const { run, calls, page, replies } = await fixture(t);
  const sample = photoBytes();
  for (const body of [image.replace("data-fullres-src=", "data-src="), image.replace('src=', 'srcset="other" src='),
    image.replace("jpeg", "svg"), image.replace("<img", '<img width="0"'), image.replaceAll("/$value", "/content")]) {
    replies.push(Response.json(page), document(body));
    await assert.rejects(run({ image: true }));
    assert.equal(calls.splice(0).length, 2);
  }
  const optimized = image.replace(ref, ref.replace("0-abc", "thumbnail"));
  replies.push(Response.json(page), document(optimized), photo(sample), Response.json(page));
  assert.deepEqual((await run({ image: true })).items, [{ mediaType: "image/jpeg", base64: Buffer.from(sample).toString("base64"), text: "" }]);
  assert.equal(calls[2]?.url, root + "resources/0-abc!1-book!456/content");
  calls.length = 0;
  for (const bad of [plain("x".repeat(4097)), plain("https://example.test"), plain("<script>"), plain("a\u202eb"),
    new Response(Uint8Array.of(255), { headers: { "Content-Type": "text/plain" } }), photo(sample),
    new Response("data", { headers: { "Content-Type": "application/octet-stream" } }), Response.redirect("https://example.test")]) {
    replies.push(Response.json(page), document(attachment), bad);
    await assert.rejects(run());
    assert.equal(calls.splice(0).length, 3);
  }
  for (const bad of [plain(), photo(new Uint8Array(10_001)), photo(Uint8Array.of(255, 216, 255, 217))]) {
    replies.push(Response.json(page), document(image), bad);
    await assert.rejects(run({ image: true }));
    assert.equal(calls.splice(0).length, 3);
  }
});

function photoBytes() {
  // Three 8x8 constant components. Each block has one zero DC code and one EOB.
  return Uint8Array.of(
    0xff, 0xd8,
    0xff, 0xe0, 0, 16, 74, 70, 73, 70, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0,
    0xff, 0xdb, 0, 67, 0, ...Array<number>(64).fill(1),
    0xff, 0xc0, 0, 17, 8, 0, 8, 0, 8, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0,
    0xff, 0xc4, 0, 38, 0, 1, ...Array<number>(16).fill(0), 0x10, 1, ...Array<number>(16).fill(0),
    0xff, 0xda, 0, 12, 3, 1, 0, 2, 0, 3, 0, 0, 63, 0, 3, 0xff, 0xd9,
  );
}

test("a reference to another notebook or a revoked page producer cannot authorize a resource", async t => {
  const { grant, page, notebook, list, calls, replies, run } = await fixture(t);
  const notebookId = await list("onenote.notebooks", {}, { ...notebook, id: "other" });
  calls.length = 0;
  await assert.rejects(run({ notebookId }));
  assert.equal(calls.length, 0);
  replies.push(Response.json(page), document(attachment), plain(), Response.json(page));
  grant.recheck = () => {
    if (calls.length === 2) grant.rights = grant.rights.filter(r => r.id !== "onenote.pages");
  };
  await assert.rejects(run());
  assert.equal(calls.length, 2);
});
