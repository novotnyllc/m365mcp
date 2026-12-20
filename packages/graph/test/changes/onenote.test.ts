import assert from "node:assert/strict";
import { Buffer } from "node:buffer";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange, isChangeContract } from "../../src/change.ts";
import { changes } from "../../src/changes/onenote.ts";
import { reads } from "../../src/reads/onenote.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const notebook = { id: "1-book", displayName: "Travel", userRole: "Owner", isShared: true, isDefault: false };
const other = { ...notebook, id: "1-other" };
const lastModifiedDateTime = "2026-04-21T03:00:00Z";
const section = { id: "1-section", displayName: "Plans", parentNotebook: notebook, lastModifiedDateTime, isDefault: false };
const page = { id: "1-page", title: "Day trip", parentSection: section, parentNotebook: notebook, lastModifiedDateTime };
const base = "https://graph.microsoft.com/v1.0/me/onenote";
const text = "Prepare <b>tea</b> & biscuits.\nBring a map.";
const paragraph = "<p>Prepare &lt;b&gt;tea&lt;/b&gt; &amp; biscuits.<br/>Bring a map.</p>";
const title = "Food & <gear>";
const documentHTML = "<!DOCTYPE html><html><head><title>Food &amp; &lt;gear&gt;</title></head><body>" + paragraph + "</body></html>";
const content = Buffer.from(documentHTML).toString("base64url");

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, data, _expires, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, data);
      return key;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: [...reads, ...changes].map(r => r.right),
    recheck() {}, async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const response = replies.shift();
    if (!response) throw new Error("lost response");
    return response;
  });
  async function listed(op: string, args: object, ...value: object[]) {
    replies.push(Response.json({ value }));
    return (await reader.read(grant, "onenote." + op, args)).items.map(item => item.id);
  }
  const [notebookId, otherId] = await listed("notebooks", {}, notebook, other);
  const [sharedId] = await listed("sharedNotebooks", {}, { ...notebook, userRole: "Contributor" });
  const [sectionId] = await listed("notebookSections", { notebookId }, section);
  const [pageId] = await listed("pages", { sectionId }, page);
  calls.length = 0;
  const create = { notebookId, sectionId, title, text };
  const append = { notebookId, sectionId, pageId, text };
  const plan = (action: "createPage" | "appendPage" | "createNotebook" | "createSection" | "createSectionGroup", args: object = action === "createPage" ? create : append) => {
    const change = changes.find(c => c.right.id === "onenote." + action);
    assert.ok(change);
    return change.plan(grant, args, reader);
  };
  return { calls, replies, grant, create, append, sharedId, otherId, plan, reader };
}

test("static OneNote page descriptors compile with narrow scopes and disjoint effects", () => {
  const actions = changes.filter(c => c.operation.topic === "onenote.pages");
  assert.deepEqual(actions.map(c => [c.right.id, c.transport.method, c.right.scopes]), [
    ["onenote.createPage", "POST", ["Notes.Create"]], ["onenote.appendPage", "PATCH", ["Notes.ReadWrite"]],
  ]);
  for (const change of actions) {
    assert.ok(isChangeContract(change) && change.requiresProof);
    assert.equal(change.preflights.length, 1);
    assert.equal(change.preflights[0]?.consumer, change.transport.operationId);
    assert.deepEqual(change.requiresRights, ["onenote.notebooks", "onenote.notebookSections",
      ...(change.transport.method === "PATCH" ? ["onenote.pages"] : [])]);
  }
  const altered = { path: "/users", notesAction: "appendPage" } as const;
  assert.throws(() => defineChange(altered));
});

test("create and append recheck the shared destination and send escaped text once", async t => {
  const { plan, calls, replies } = await fixture(t);
  const targets = new Set<string>();
  for (const action of ["createPage", "appendPage"] as const) {
    const create = action === "createPage";
    const effect = plan(action);
    const original = create ? section : page;
    replies.push(Response.json({ ...original, links: "hidden", content: "hidden" }), Response.json(original));
    const approved = await effect.review();
    assert.ok(approved.target && approved.expiresAt && approved.expiresAt > Date.now());
    targets.add(approved.target);
    assert.match(JSON.stringify(approved.fields), /Travel.*1-book.*true.*Plans.*1-section/);
    assert.match(JSON.stringify(approved.fields), /Prepare.*Bring a map.*no atomic version check/);
    assert.doesNotMatch(JSON.stringify(approved), /ref_|hidden|https:|<html>/);
    if (!create) assert.match(JSON.stringify(approved.fields), /Day trip.*1-page/);
    assert.deepEqual(await effect.review(), approved);
    const path = create ? "/sections/1-section" : "/pages/1-page";
    assert.equal(calls.length, 2);
    for (const call of calls.splice(0)) {
      const url = new URL(call.url);
      assert.equal(call.method, "GET");
      assert.equal(url.origin + url.pathname, base + path);
      assert.deepEqual(Object.fromEntries(url.searchParams), {
        $select: create ? "id,displayName,lastModifiedDateTime" : "id,title,lastModifiedDateTime",
        $expand: create ? "parentNotebook" : "parentNotebook,parentSection",
      });
    }
    replies.push(create ? Response.json({ id: "1-created", title, content, parentSection: section }, { status: 201 }) :
      new Response(null, { status: 204 }));
    const submit = effect.prepare(approved, "synthetic");
    assert.deepEqual(await submit(), { status: create ? "Completed" : "Accepted" });
    await assert.rejects(submit());
    assert.throws(() => effect.prepare(approved, "synthetic"));
    assert.equal(calls.length, 1);
    const call = calls.shift();
    assert.ok(call);
    assert.equal(call.redirect, "manual");
    assert.equal(call.method, create ? "POST" : "PATCH");
    assert.equal(call.url, base + path + (create ? "/pages" : "/content"));
    assert.equal(call.headers.get("content-type"), create ? "text/html; charset=utf-8" : "application/json");
    assert.equal(await call.text(), create ? documentHTML :
      JSON.stringify([{ action: "append", target: "body", content: paragraph }]));
  }
  assert.equal(targets.size, 1);
});

test("wrong role, parent, stale state, unsupported input and revoked producer each block the change", async t => {
  const { plan, calls, replies, grant, create, append, otherId, sharedId } = await fixture(t);
  for (const args of [{ text: "" }, { text: "x".repeat(1501) }, { text: "\u202ehidden" }, { title: "wrong" },
    { text: "https://example.test" }, { html: "<p>test</p>" }, { pageId: page.id }, { target: "#row" }]) {
    assert.throws(() => plan("appendPage", { ...append, ...args }), { code: "invalid_arguments" });
  }
  for (const notebookId of [otherId, sharedId]) {
    await assert.rejects(plan("createPage", { ...create, notebookId }).review());
  }
  assert.equal(calls.length, 0);
  for (const current of [{ ...page, parentNotebook: { ...notebook, userRole: "Contributor" } },
    { ...page, parentNotebook: other }, { ...page, parentSection: { ...section, id: "wrong" } },
    { ...page, lastModifiedDateTime: null }, { ...page, id: "wrong" }]) {
    replies.push(Response.json(current));
    await assert.rejects(plan("appendPage").review());
  }
  const effect = plan("appendPage");
  replies.push(Response.json(page), Response.json({ ...page, lastModifiedDateTime: "2026-04-21T03:00:01Z" }));
  const first = await effect.review();
  await effect.review();
  assert.throws(() => effect.prepare(first, "synthetic"));
  replies.push(Response.json(page));
  const latest = await effect.review();
  const run = effect.prepare(latest, "synthetic");
  grant.rights = grant.rights.filter(r => r.id !== "onenote.notebooks");
  await assert.rejects(run());
  assert.ok(calls.every(call => call.method === "GET"));
  grant.rights = [];
  assert.throws(() => plan("createPage"));
});

test("inconsistent create results and ambiguous append failures never trigger a retry", async t => {
  const { plan, calls, replies } = await fixture(t);
  for (const response of [Response.json({ title, id: "1-created" }, { status: 200 }),
    Response.json({ title, id: "1-created", parentSection: { id: "other" } }, { status: 201 })]) {
    replies.push(Response.json(section), response);
    const effect = plan("createPage");
    assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), { status: "Unknown" });
  }
  for (const status of [412, 0, 503]) {
    replies.push(Response.json(page));
    if (status) replies.push(new Response(null, { status }));
    const effect = plan("appendPage");
    assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(),
      status === 412 ? { status: "Rejected", conflict: true } : { status: "Unknown" });
  }
  assert.equal(calls.filter(r => r.method !== "GET").length, 5);
});

test("notebook creation has one personal destination, one name, and no remote preflight", async t => {
  const { calls, replies, grant, plan } = await fixture(t);
  const action = "createNotebook";
  grant.rights = grant.rights.filter(r => r.id === "onenote.createNotebook");
  const args = { displayName: "旅の計画" };
  for (const displayName of ["", "a".repeat(129), "A/B", "C:D", "A\\B", "a?b", "a|b", "<b>", "a*b", " ", "name.", "name\u200b"]) {
    assert.throws(() => plan(action, { displayName }), { code: "invalid_arguments" });
  }
  assert.throws(() => plan(action, { ...args, userId: "other" }), { code: "invalid_arguments" });
  assert.throws(() => plan(action, { ...args, isShared: true }), { code: "invalid_arguments" });
  const effect = plan(action, args);
  const review = await effect.review();
  assert.deepEqual(review.fields, [
    { label: "Destination", value: "/me/onenote/notebooks" }, { label: "New notebook name", value: args.displayName },
  ]);
  assert.equal(review.expiresAt, undefined);
  assert.equal(calls.length, 0);
  replies.push(Response.json({ ...notebook, ...args, isShared: false, links: "hidden" }, { status: 201 }));
  const start = effect.prepare(review, "synthetic");
  assert.deepEqual(await start(), { status: "Completed" });
  await assert.rejects(start());
  const [request] = calls;
  assert.ok(request);
  assert.equal(calls.length, 1);
  assert.equal(request.url, base + "/notebooks");
  assert.equal(request.method, "POST");
  assert.equal(request.redirect, "manual");
  assert.equal(request.headers.get("content-type"), "application/json");
  assert.deepEqual(await request.json(), args);
});

test("section and group creation bind the same owner notebook, role, audience and last modification", async t => {
  const { calls, replies, grant, create, sharedId, plan } = await fixture(t);
  const args = { notebookId: create.notebookId, displayName: "Weekend" };
  const current = { ...notebook, lastModifiedDateTime };
  const targets = new Set<string>();
  for (const action of ["createSection", "createSectionGroup"] as const) {
    for (const displayName of ["x".repeat(51), "a#b", "a&b", "a~b", "a%b", "a'b", "test\nline"]) {
      assert.throws(() => plan(action, { ...args, displayName }), { code: "invalid_arguments" });
    }
    assert.throws(() => plan(action, { ...args, notebookId: "1-book" }), { code: "invalid_arguments" });
    await assert.rejects(plan(action, { ...args, notebookId: sharedId }).review());
    assert.equal(calls.length, 0);
    const effect = plan(action, args);
    replies.push(Response.json(current), Response.json(current),
      Response.json({ id: "1-created", displayName: args.displayName, parentNotebook: notebook }, { status: 201 }));
    const approved = await effect.review();
    assert.ok(approved.expiresAt && approved.target);
    targets.add(approved.target);
    assert.match(JSON.stringify(approved.fields), /Travel.*1-book.*true.*no atomic version check.*Weekend/);
    assert.deepEqual(await effect.review(), approved);
    assert.deepEqual(await effect.prepare(approved, "synthetic")(), { status: "Completed" });
    assert.equal(calls.length, 3);
    for (const request of calls.splice(0, 2)) {
      assert.equal(request.method, "GET");
      const url = new URL(request.url);
      assert.equal(url.origin + url.pathname, base + "/notebooks/1-book");
      assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "id,displayName,lastModifiedDateTime,userRole,isShared" });
    }
    const request = calls.shift();
    assert.ok(request);
    assert.equal(request.method, "POST");
    assert.equal(request.redirect, "manual");
    assert.equal(request.url, base + "/notebooks/1-book/" + (action === "createSection" ? "sections" : "sectionGroups"));
    assert.deepEqual(await request.json(), { displayName: "Weekend" });
  }
  assert.equal(targets.size, 1);
  const effect = plan("createSection", args);
  replies.push(Response.json(current), Response.json({ ...current, isShared: false }));
  const before = await effect.review();
  await effect.review();
  assert.throws(() => effect.prepare(before, "synthetic"));
  replies.push(Response.json(current));
  const start = effect.prepare(await effect.review(), "synthetic");
  grant.rights = grant.rights.filter(r => r.id !== "onenote.notebooks");
  await assert.rejects(start());
  assert.ok(calls.every(r => r.method === "GET"));
});

test("unknown ownership blocks creation, and ambiguous responses stay unknown", async t => {
  const { calls, replies, create, plan } = await fixture(t);
  const args = { notebookId: create.notebookId, displayName: "Travel" };
  const current = { ...notebook, lastModifiedDateTime };
  for (const modified of [{ userRole: "Contributor" }, { id: "other" }, { isShared: null }, { lastModifiedDateTime: null }]) {
    replies.push(Response.json({ ...current, ...modified }));
    await assert.rejects(plan("createSection", args).review());
  }
  assert.ok(calls.every(r => r.method === "GET"));
  for (const modified of [{ isShared: true }, { userRole: "Reader" }, { displayName: "Different" }]) {
    const effect = plan("createNotebook", { displayName: "Travel" });
    replies.push(Response.json({ ...notebook, isShared: false, ...modified }, { status: 201 }));
    assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), { status: "Unknown" });
  }
  const effect = plan("createSectionGroup", args);
  replies.push(Response.json(current), Response.json({ id: "1-group", displayName: "Travel" }, { status: 200 }));
  assert.deepEqual(await effect.prepare(await effect.review(), "synthetic")(), { status: "Unknown" });
  assert.equal(calls.filter(r => r.method === "POST").length, 4);
});

test("a missing notebook proof cannot change the destination to the personal root", async t => {
  const { plan, calls, create, reader } = await fixture(t);
  t.mock.method(reader, "resolveChange", async () => undefined);
  for (const action of ["createSection", "createSectionGroup"] as const) {
    const effect = plan(action, { notebookId: create.notebookId, displayName: "Travel" });
    await assert.rejects(effect.review(), { code: "unavailable" });
  }
  assert.equal(calls.length, 0);
});

test("a page creation needs its approved section and title with no contradictory notebook", async t => {
  const { plan, calls, replies } = await fixture(t);
  const created = { id: "1-created", title, content, parentSection: { id: section.id } };
  for (const change of [
    { parentSection: undefined }, { parentSection: null }, { parentSection: {} }, { parentSection: { id: "other" } },
    { title: "Different" }, { id: section.id }, { id: notebook.id }, { parentNotebook: other },
    { parentSection: { ...section, parentNotebook: other } },
  ]) {
    replies.push(Response.json(section), Response.json({ ...created, ...change }, { status: 201 }));
    const effect = plan("createPage");
    const approved = await effect.review();
    const submit = effect.prepare(approved, "synthetic");
    assert.deepEqual(await submit(), { status: "Unknown" });
    await assert.rejects(submit());
    assert.throws(() => effect.prepare(approved, "synthetic"));
    assert.deepEqual(calls.splice(0).map(call => call.method), ["GET", "POST"]);
  }
});

test("direct sections and groups require the approved notebook and name, with no intervening group", async t => {
  const { plan, calls, replies, create } = await fixture(t);
  const args = { notebookId: create.notebookId, displayName: "Travel" };
  const created = { id: "1-created", displayName: args.displayName, parentNotebook: { id: notebook.id } };
  for (const action of ["createSection", "createSectionGroup"] as const) {
    for (const change of [
      { parentNotebook: undefined }, { parentNotebook: null }, { parentNotebook: {} }, { parentNotebook: other },
      { displayName: "Different" }, { id: notebook.id }, { parentSectionGroup: { id: "1-group" } },
    ]) {
      replies.push(Response.json({ ...notebook, lastModifiedDateTime }), Response.json({ ...created, ...change }, { status: 201 }));
      const effect = plan(action, args);
      const approved = await effect.review();
      const submit = effect.prepare(approved, "synthetic");
      assert.deepEqual(await submit(), { status: "Unknown" });
      await assert.rejects(submit());
      assert.throws(() => effect.prepare(approved, "synthetic"));
      assert.deepEqual(calls.splice(0).map(call => call.method), ["GET", "POST"]);
    }
  }
});

test("a page confirmation compares decoded text exactly and does not follow content URLs", async t => {
  const { plan, calls, replies, grant } = await fixture(t);
  grant.rights = grant.rights.filter(r => ["onenote.notebooks", "onenote.notebookSections", "onenote.createPage"].includes(r.id));
  const encoded = (html: string) => Buffer.from(html).toString("base64url");
  const reformatted = documentHTML.replace(paragraph, '<div style="position:absolute;left:45px;top:90px">\n' +
    '<p lang="en"><span>Prepare &lt;b&gt;tea&lt;/b&gt; &#38; biscuits.</span></p>\n<p>Bring a map.</p></div>');
  for (const [body, expected] of [
    [encoded(reformatted), "Completed"],
    [undefined, "Unknown"], [null, "Unknown"], [text, "Unknown"], [documentHTML, "Unknown"],
    [content + "*", "Unknown"], [Buffer.from([0xff, 0xfe]).toString("base64url"), "Unknown"],
    [encoded(documentHTML.replace("tea", "coffee")), "Unknown"],
    [encoded(documentHTML.replace("tea", "tea ")), "Unknown"],
    [encoded(documentHTML.replace("<br/>", "<br/><br/>")), "Unknown"],
    [encoded(documentHTML.replace("Food", "Other")), "Unknown"],
    [encoded(documentHTML.replace("<p>", "<p hidden>")), "Unknown"],
    [encoded(documentHTML.replace("</p>", "<a href='https://example.test'>extra</a></p>")), "Unknown"],
    [encoded(documentHTML.replace("</body>", "<p>extra</p></body>")), "Unknown"],
    [encoded(documentHTML.replace("</body>", "")), "Unknown"],
    [encoded(" ".repeat(65_536) + documentHTML), "Unknown"],
  ] as const) {
    replies.push(Response.json(section), Response.json({ id: "1-created", parentSection: { id: section.id },
      title, content: body, contentUrl: "https://example.test", text }, { status: 201 }));
    const effect = plan("createPage");
    const submit = effect.prepare(await effect.review(), "synthetic");
    assert.deepEqual(await submit(), { status: expected });
    await assert.rejects(submit());
    assert.deepEqual(calls.splice(0).map(call => call.method), ["GET", "POST"]);
  }
});
