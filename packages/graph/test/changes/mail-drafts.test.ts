import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { draftActions } from "../../src/changes/mail-actions.ts";
import { effectRights } from "../../src/mail-effect-contracts.ts";
import { issueMail } from "../../src/mail-references.ts";
import { rights } from "../../src/mail.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const address = (value: string) => ({ emailAddress: { address: value } });
const self = "me@example.test";
const author = "author@example.test";
const recipient = "pat@example.test";
const text = (content: string) => ({ contentType: "text", content });
const plain = { headers: { "Preference-Applied": 'outlook.body-content-type="text"' } };
const source = { id: "SOURCE=", parentFolderId: "ORIGINAL=", changeKey: "A=", isDraft: false, subject: "Minutes",
  internetMessageId: "<source@example.test>", body: text("Agenda"), conversationId: "THREAD=", from: address(author),
  sender: address(author), replyTo: [], toRecipients: [address(self), address(recipient)], ccRecipients: [],
  bccRecipients: [], hasAttachments: false };

async function setup(t: TestContext, action: typeof draftActions[number]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _until, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } });
  const calls: Request[] = [];
  const responses: Response[] = [];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    const response = responses.shift();
    if (!response) throw Error("Lost response");
    return response;
  });
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "actor" }, clientId: "client", lineage: "root", generation: 1, revision: 1, rev: "current",
    rights: [...rights, action.right], policyVersion: "p", recheck() {},
    async dispatch(id, prepare) {
      assert.equal(id, action.right.id);
      const before = calls.length;
      const pending = prepare("synthetic")();
      assert.equal(calls.length, before + 1);
      return pending;
    },
  };
  const item = { ...source };
  const expiresAt = Date.now() + 500_000;
  const vault = {
    async get(_lineage: string, key: string) { return store.get(key); },
    async put(_lineage: string, value: string) { const key = crypto.randomUUID(); store.set(key, value); return key; },
  };
  await issueMail(grant, vault, "mail.folderMessages", [item], expiresAt, grant.recheck, source.parentFolderId);
  const reply = action.right.id === "mail.createReplyAll";
  const args = { id: item.id, body: "Response", to: reply ? [author, recipient] : [recipient], cc: [] };
  const draft = {
    ...source, id: "DRAFT=", parentFolderId: "DRAFTS=", isDraft: true, changeKey: "B=",
    from: address(self), sender: address(self), toRecipients: args.to.map(address),
    subject: (reply ? "RE: " : "FW: ") + source.subject, body: text("Response\r\n\r\n> Agenda"),
  };
  const plan = (g = grant) => action.plan(g, args, reader);
  async function review(row = source) {
    const p = plan();
    responses.push(Response.json({ id: grant.identity.oid, mail: self }), Response.json({ id: "DRAFTS=" }),
      Response.json(row, plain), Response.json({ value: [] }));
    const preview = await p.review();
    assert.equal(preview.expiresAt, expiresAt);
    assert.doesNotMatch(JSON.stringify(preview), /SOURCE=|DRAFTS=|THREAD=|source@example/);
    return { p, preview };
  }
  return { calls, responses, grant, args, plan, review, draft };
}

for (const action of draftActions) {
  test(action.right.id + " refuses inherited baseline rights, stale or cross-account references and late revocation", async t => {
    const { grant, plan, review, calls, responses } = await setup(t, action);
    assert.throws(() => defineChange({ mailAction: action.right.id, send: true } as never));
    assert.throws(() => plan({ ...grant, rights: [...rights, ...effectRights] }));
    assert.throws(() => plan({ ...grant, rights: [action.right] }));
    assert.throws(() => plan({ ...grant, rights: [...rights, { ...action.right, limits: "stale" }] }));
    await assert.rejects(plan({ ...grant, generation: grant.generation + 1 }).review());
    assert.equal(calls.length, 0);
    await assert.rejects(review({ ...source, parentFolderId: "Moved=" }));
    responses.length = 0;
    const { p, preview } = await review();
    const dispatch = p.prepare(preview, "synthetic");
    grant.rights = rights;
    await assert.rejects(dispatch());
    assert.ok(calls.every(c => c.method === "GET"));
    await assert.rejects(dispatch());
  });
  test(action.right.id + " denies partial, contradictory and unverified creation without exposing or replaying a draft", async t => {
    const { calls, plan, review, responses, draft } = await setup(t, action);
    async function run(receipt?: Response, ...checks: Response[]) {
      const { p, preview } = await review();
      if (receipt) responses.push(receipt, ...checks);
      const dispatch = p.prepare(preview, "synthetic");
      const start = calls.length;
      const pending = dispatch();
      assert.equal(calls.length, start + 1);
      const result = await pending;
      assert.equal(calls.slice(start).filter(c => c.method === "POST").length, 1);
      assert.throws(() => p.prepare(preview, "synthetic"));
      await assert.rejects(dispatch());
      assert.equal(responses.length, 0);
      return result;
    }
    for (const patch of [{ id: source.id }, { isDraft: false }, { parentFolderId: "Wrong=" }, { conversationId: "Wrong=" },
      { body: text("Unexpected generated quote") }, { toRecipients: [address(self)] }, { bccRecipients: [address(self)] },
      { ccRecipients: [address(self)] }, { sender: address(author) }, { hasAttachments: true }, { attachments: [{ id: "A" }] }]) {
      assert.deepEqual(await run(Response.json({ ...draft, ...patch }, { status: 201 })), { status: "Unknown" });
    }
    for (const status of [200, 202]) {
      assert.deepEqual(await run(Response.json(draft, { status })), { status: "Unknown" });
    }
    assert.deepEqual(await run(), { status: "Unknown" });
    assert.deepEqual(await run(new Response(null, { status: 412 })), { status: "Rejected", conflict: true });
    assert.deepEqual(await run(Response.json(draft, { status: 201 }), Response.json({ ...draft, changeKey: "Other" }, plain)), { status: "Unknown" });
    assert.deepEqual(await run(Response.json(draft, { status: 201 }), Response.json(draft, plain),
      Response.json({ value: [] }), Response.json({ ...source, changeKey: "Race" }, plain)), { status: "Unknown" });
    assert.deepEqual(await run(new Response(null, { status: 503, headers: { "Retry-After": "60" } })), { status: "Unknown" });
    await assert.rejects(plan().review(), { code: "throttled" });
  });
}
