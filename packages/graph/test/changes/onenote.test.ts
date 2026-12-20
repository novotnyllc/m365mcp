import assert from "node:assert/strict";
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
  const plan = (action: "createPage" | "appendPage", args: object = action === "createPage" ? create : append) => {
    const change = changes.find(c => c.right.id === "onenote." + action);
    assert.ok(change);
    return change.plan(grant, args, reader);
  };
  return { calls, replies, grant, create, append, sharedId, otherId, plan };
}

test("only the two static OneNote descriptors compile, with narrow scopes and disjoint effects", () => {
  assert.deepEqual(changes.map(c => [c.right.id, c.transport.method, c.right.scopes]), [
    ["onenote.createPage", "POST", ["Notes.Create"]], ["onenote.appendPage", "PATCH", ["Notes.ReadWrite"]],
  ]);
  for (const change of changes) {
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
    replies.push(create ? Response.json({ id: "1-created", title, parentSection: section }, { status: 201 }) :
      new Response(null, { status: 204 }));
    const submit = effect.prepare(approved, "synthetic");
    assert.deepEqual(await submit(), { status: "Completed" });
    await assert.rejects(submit());
    assert.throws(() => effect.prepare(approved, "synthetic"));
    assert.equal(calls.length, 1);
    const call = calls.shift();
    assert.ok(call);
    assert.equal(call.redirect, "manual");
    assert.equal(call.method, create ? "POST" : "PATCH");
    assert.equal(call.url, base + path + (create ? "/pages" : "/content"));
    assert.equal(call.headers.get("content-type"), create ? "text/html; charset=utf-8" : "application/json");
    assert.equal(await call.text(), create ?
      "<!DOCTYPE html><html><head><title>Food &amp; &lt;gear&gt;</title></head><body>" + paragraph + "</body></html>" :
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
