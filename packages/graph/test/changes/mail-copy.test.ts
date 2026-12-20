import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { copy } from "../../src/changes/mail-actions.ts";
import { evidenceChanges, extraChanges } from "../../src/registry.ts";
import { rights } from "../../src/mail.ts";
import { reads } from "../../src/reads/mail.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../../src/transport.ts";

const message = {
  id: "SOURCE=", parentFolderId: "FROM=", subject: "Paper", isDraft: false, hasAttachments: true,
  changeKey: "V1", internetMessageId: "<private@example.test>", conversationId: "THREAD=",
  from: { emailAddress: { address: "author@example.test" } },
  sender: { emailAddress: { address: "sender@example.test" } },
  body: { content: "PRIVATE" }, categories: [], flag: null,
};
const folder = { id: "TO=", displayName: "Archive", parentFolderId: "WORK=", wellKnownName: null, isHidden: false,
  unreadItemCount: 1, totalItemCount: 1, childFolderCount: 0 };
const receipt = { ...message, id: "NEW=", parentFolderId: folder.id, changeKey: "V2" };
const origin = "https://graph.microsoft.com/v1.0/me/";

async function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async get(_, key) { return store.get(key); },
    async put(_, value, _expiry, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  };
  const producers = reads.filter(r => ["mail.messages.targets", "mail.folders.targets", "mail.folders.get"].includes(r.right.id));
  const reader = new MailReader(() => cursors, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  }, producers);
  const grant: GraphGrant = {
    identity: { tid: "home", oid: "actor" }, clientId: "client", lineage: "one", generation: 1, revision: 1, rev: "current",
    rights: [copy.right, ...rights, ...producers.map(p => p.right)], policyVersion: "p", recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const folders: Record<string, Record<string, unknown>> = {
    msgfolderroot: { id: "ROOT=" }, deleteditems: { id: "TRASH=" },
    "FROM=": { ...folder, id: "FROM=", parentFolderId: "PERSONAL=" },
    "PERSONAL=": { ...folder, id: "PERSONAL=", displayName: "Personal", parentFolderId: "ROOT=" },
    "TO=": { ...folder }, "WORK=": { ...folder, id: "WORK=", displayName: "Work", parentFolderId: "ROOT=" },
    "TRASH=": { ...folder, id: "TRASH=", displayName: "Trash", parentFolderId: "ROOT=" },
  };
  const responses: Response[] = [];
  const source = { ...message };
  let after: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    const url = new URL(request.url);
    if (url.pathname.startsWith("/beta/")) {
      if (url.pathname === "/beta/me/messages") return Response.json({ value: [message] });
      return Response.json(url.pathname === "/beta/me/mailFolders" ? { value: [folder] } : folder);
    }
    calls.push(request);
    if (request.method === "POST") {
      const response = responses.shift();
      if (!response) throw Error("Lost response");
      return response;
    }
    const key = decodeURIComponent(url.pathname.split("/").at(-1)!);
    if (key === message.id) return Response.json(after ?? source);
    return Response.json(folders[key] ?? {});
  });
  const msg = await reader.read(grant, "mail.messages.targets", {});
  const target = await reader.read(grant, "mail.folders.targets", {});
  const folderId = target.items[0]!.id;
  const detail = await reader.read(grant, "mail.folders.get", { folderId });
  const args = { messageId: msg.items[0]!.id, destinationId: detail.items[0]!.id };
  const plan = (input: unknown = args, g = grant) => copy.plan(g, input, reader);
  return { plan, grant, calls, folders, source, responses, args, folderId, changeOriginal(row: unknown) { after = row; } };
}

test("copy accepts matching metadata in the destination and checks the source version after the sole POST", async t => {
  const { plan, calls, responses } = await setup(t);
  assert.ok(evidenceChanges.includes(copy));
  assert.equal(extraChanges.find(change => change.right.id === copy.right.id), copy);
  assert.deepEqual(copy.right.requiresRights, ["mail.read"]);
  assert.deepEqual(copy.right.requiresAny, [["mail.messages.targets"], ["mail.folders.get"]]);
  assert.equal(copy.operation.right, "mail.copy");
  assert.equal(copy.transport.scope, "Mail.ReadWrite");
  assert.equal(copy.right.revision, "2");
  assert.deepEqual(JSON.parse(copy.transport.projection), { status: "Accepted" });
  assert.equal(JSON.parse(copy.transport.preconditions).assurance, "returnedCopyMetadataAndSourceVersion");
  assert.throws(() => defineChange({ mailAction: "mail.copy", path: "elsewhere" } as never));
  const p = plan();
  const review = await p.review();
  assert.deepEqual(await p.review(), review);
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE|private@example|SOURCE=|THREAD=|TO=|V1/);
  assert.match(review.fields.at(-1)!.value, /^[A-Za-z0-9_-]{12}$/);
  assert.deepEqual(review.fields.slice(0, -1).map(f => f.value),
    ['"Paper"', "sender@example.test", "author@example.test", '"Personal" / "Archive"', '"Work" / "Archive"',
      "Outlook reports non-inline attachments. Inline images are not checked."]);
  assert.deepEqual(calls.slice(0, 7).map(c => new URL(c.url).pathname.split("/").at(-1)),
    ["SOURCE%3D", "msgfolderroot", "deleteditems", "FROM%3D", "PERSONAL%3D", "TO%3D", "WORK%3D"]);
  for (const request of calls) {
    assert.equal(request.method, "GET");
    assert.doesNotMatch(request.url, /body|content|recipient|expand/i);
    assert.equal(request.redirect, "manual");
  }
  responses.push(Response.json(receipt, { status: 201 }));
  const dispatch = p.prepare(review, "approved");
  assert.throws(() => p.prepare(review, "approved"));
  const outcome = dispatch();
  const post = calls.at(-1)!;
  assert.equal(post.method, "POST");
  assert.equal(post.url, origin + "messages/SOURCE%3D/copy");
  assert.equal(post.headers.get("Content-Type"), "application/json");
  assert.equal(await post.text(), '{"destinationId":"TO="}');
  assert.deepEqual(await outcome, { status: "Accepted" });
  assert.equal(calls.at(-1)!.url, calls[0]!.url);
  assert.equal(calls.at(-1)!.method, "GET");
  await assert.rejects(dispatch());
  assert.equal(calls.filter(req => req.method === "POST").length, 1);
});

test("copy declines stale, forged, unverified and revoked authorities before dispatch", async t => {
  const { grant, plan, args, calls, folderId } = await setup(t);
  for (const input of [{ ...args, messageId: message.id }, { ...args, destinationId: folder.id }, { ...args, send: true }]) {
    assert.throws(() => plan(input));
  }
  for (const stale of [{ revision: "1" }, { limits: "obsolete" }]) {
    assert.throws(() => plan(args, { ...grant, rights: grant.rights.map(r => r.id === "mail.copy" ? { ...r, ...stale } : r) }));
  }
  for (const id of grant.rights.map(r => r.id)) {
    const change = { ...grant, rights: grant.rights.filter(r => r.id !== id) };
    await assert.rejects(async () => plan(args, change).review());
  }
  await assert.rejects(plan({ ...args, destinationId: folderId }).review());
  await assert.rejects(plan(args, { ...grant, generation: 2 }).review());
  assert.equal(calls.length, 0);
  const p = plan();
  const approved = await p.review();
  const dispatch = p.prepare(approved, "fake");
  grant.rights = grant.rights.filter(r => r.id !== "mail.messages.targets");
  await assert.rejects(dispatch());
  assert.ok(calls.every(c => c.method === "GET"));
});

test("drafts, unverified versions, unsafe folder paths and changes after approval all prevent copy", async t => {
  const { plan, source, folders, calls } = await setup(t);
  for (const patch of [{ isDraft: true }, { changeKey: "" }, { internetMessageId: "" }, { sender: {} }, { id: "OTHER=" }]) {
    Object.assign(source, message, patch);
    await assert.rejects(plan().review());
  }
  Object.assign(source, message);
  for (const patch of [{ parentFolderId: "TRASH=" }, { parentFolderId: "TO=" }, { id: "OTHER=" }, { isHidden: true },
    { parentFolderId: "PERSONAL=" }, { displayName: " " }, { displayName: "Trick\u202e" }]) {
    folders["TO="] = { ...folder, ...patch };
    await assert.rejects(plan().review());
  }
  folders["TO="] = { ...folder };
  const p = plan();
  const approved = await p.review();
  source.changeKey = "V2";
  assert.notDeepEqual(await p.review(), approved);
  assert.throws(() => p.prepare(approved, "fake"));
  const q = plan();
  const before = await q.review();
  folders["WORK="]!.displayName = "Shared";
  assert.notDeepEqual(await q.review(), before);
  assert.throws(() => q.prepare(before, "fake"));
  assert.ok(calls.every(c => c.method === "GET"));
});

test("uncorroborated or lost copy receipts and changed originals never produce an ID or a second write", async t => {
  const { plan, responses, calls, changeOriginal } = await setup(t);
  async function exercise(response?: Response) {
    const p = plan();
    const review = await p.review();
    if (response) responses.push(response);
    const start = calls.length;
    const result = await p.prepare(review, "fake")();
    assert.equal(calls.slice(start).filter(req => req.method === "POST").length, 1);
    assert.throws(() => p.prepare(review, "fake"));
    return result;
  }
  for (const patch of [{ id: undefined }, { id: message.id }, { parentFolderId: "OTHER=" }, { conversationId: "OTHER=" },
    { internetMessageId: "other" }, { changeKey: message.changeKey }, { subject: "Other" }, { sender: message.from },
    { isDraft: true }, { hasAttachments: false }, { "@odata.nextLink": "https://example.test/" }]) {
    assert.deepEqual(await exercise(Response.json({ ...receipt, ...patch }, { status: 201 })), { status: "Unknown" });
  }
  assert.deepEqual(await exercise(new Response(null, { status: 412 })), { status: "Rejected", conflict: true });
  assert.deepEqual(await exercise(), { status: "Unknown" });
  assert.deepEqual(await exercise(new Response(null, { status: 202 })), { status: "Unknown" });
  for (const after of [{}, { ...message, changeKey: "V2" }, { ...message, parentFolderId: "MOVED=" }]) {
    const p = plan();
    const review = await p.review();
    responses.push(Response.json(receipt, { status: 201 }));
    changeOriginal(after);
    assert.deepEqual(await p.prepare(review, "fake")(), { status: "Unknown" });
    changeOriginal(undefined);
  }
});

for (const hasAttachments of [false, true]) {
  test("copy accepts only metadata evidence when bodies and attachment evidence differ, indicator " + hasAttachments, async t => {
    const { plan, calls, source, responses } = await setup(t);
    source.hasAttachments = hasAttachments;
    Object.assign(source, { attachments: [{ id: "privateOriginal", isInline: !hasAttachments }] });
    const p = plan();
    const review = await p.review();
    const indicator = review.fields.find(field => field.label === "Attachment indicator")?.value;
    assert.match(String(indicator), hasAttachments ? /Inline images are not checked/ : /Inline images may still be present/);
    assert.doesNotMatch(JSON.stringify(review), /PRIVATE|privateOriginal/);
    responses.push(Response.json({
      ...receipt, hasAttachments, body: { content: "different body" },
      attachments: [{ id: "differentFile", isInline: !hasAttachments, contentBytes: "different data" }],
    }, { status: 201 }));
    const once = p.prepare(review, "approved");
    assert.deepEqual(await once(), { status: "Accepted" });
    await assert.rejects(once());
    assert.equal(calls.filter(req => req.method === "POST").length, 1);
    assert.ok(calls.every(req => !/body|content|expand|\/attachments|differentFile|privateOriginal/i.test(req.url)));
  });
}
