import assert from "node:assert/strict";
import { test } from "node:test";
import { opaque } from "@m365mcp/broker/src/clients.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { storage } from "@m365mcp/broker/test/storage.mjs";
import { delegatedScopes, operations, rights } from "@m365mcp/graph/src/catalog.ts";
import { normalize } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { renderChoices } from "../src/consent.ts";
import { cursors } from "../src/cursors.ts";
import { effects, intentPattern, newIntentId } from "../src/effects.ts";
import { mcp } from "../src/mcp.ts";

const issuer = "https://example.test";
const discover = "microsoft365_discover";
const execute = "microsoft365_execute";
function grant(...enabled) {
  return {
    identity: { tid: "t", oid: "s", name: "Sam" }, clientId: "c", lineage: opaque(),
    profileId: "pr_first", generation: 1, revision: 2, rev: opaque(), policyVersion: "p",
    rights: rights.filter(r => enabled.includes(r.id)),
    eligible: rights.map(r => ({ ...r, status: enabled.includes(r.id) ? "on" : "off" })),
    recheck() {},
    approvalLink: () => issuer + "/approve?ticket=" + opaque(),
    dispatch() { throw Error("Unexpected workload access"); },
  };
}

function fixture(t) {
  const { db, sql } = storage();
  t.after(() => db.close());
  const keys = new Keyring({
    ISSUER: issuer, ENTRA_CLIENT_ID: "app", BROKER_KEYS: JSON.stringify({ active: "a", keys: { a: opaque() } }),
  }, "https://graph.microsoft.com");
  const pages = cursors(sql, keys);
  const mail = new MailReader(g => pages.store(g, "mail"), sql);
  const changes = effects(sql, keys, mail);
  return async function invoke(current, name, args, readOnly = false) {
    const request = new Request(issuer + "/mcp", {
      method: "POST",
      headers: { "Content-Type": "application/json", Accept: "application/json, text/event-stream",
        "MCP-Protocol-Version": "2025-06-18" },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: name ? "tools/call" : "tools/list",
        params: { name, arguments: args, _meta: { "openai/readOnly": readOnly } } }),
    });
    const response = await mcp(request, current, mail, pages.store(current, "discovery"), changes);
    assert.equal(response.status, 200);
    const raw = await response.text();
    assert.ok(Buffer.byteLength(raw) < (name ? 12288 : 5000));
    const { result } = JSON.parse(raw);
    if (!name) return result.tools;
    if (result.isError) return result;
    const text = result.content[0].text;
    return name === execute ? JSON.parse(text) : text;
  };
}

test("each change has its own consent, localized discovery and validated example", async t => {
  const invoke = fixture(t);
  assert.deepEqual(delegatedScopes, ["User.Read", "Mail.Read", "Mail.ReadWrite", "Mail.Send"]);
  const all = grant(...rights.map(r => r.id));
  assert.deepEqual(rights.map(r => r.label), [
    "Read mail", "File mail", "Create new drafts", "Draft replies", "Edit existing drafts", "Send new message",
  ]);
  const listing = await invoke(all);
  assert.deepEqual(listing.map(tool => tool.name), ["get_me", discover, execute]);
  assert.ok(listing[2].inputSchema.properties.intentId);
  for (const language of ["en", "es", "ja"]) {
    const form = renderChoices(all.identity, rights, { selected: [], pending: [], language });
    assert.doesNotMatch(form, / checked/);
    for (const operation of operations.filter(o => o.effect !== "read")) {
      const task = operation.label[language];
      assert.ok(form.includes(task));
      const answer = await invoke(all, discover, { task, locale: language });
      assert.ok(answer.includes(operation.op + "("));
      const detail = await invoke(all, discover, { op: operation.op, locale: language });
      const example = JSON.parse(detail.split("example ")[1]);
      assert.equal(example.rev, all.rev);
      assert.match(example.intentId, intentPattern);
      assert.equal(normalize(example.op, example.args).op, operation.op);
    }
  }
  for (const task of ["Shorten the opening of a draft already in Outlook", "Revise the opening of my draft",
    "Acortar el inicio de mi borrador", "下書きの冒頭を短くして"]) {
    const matches = await invoke(all, discover, { task });
    assert.match(matches, /mail\.editDraft\(/);
    assert.doesNotMatch(matches, /mail\.createDraft|mail\.createReply|mail\.send/);
  }
  for (const [locale, task] of [
    ["en", "Send the prepared reply"], ["en", "Send the prepared response"],
    ["ja", "返信を送信"], ["ja", "返事を送って"], ["es", "Enviar el borrador"], ["es", "Enviar mi contestación"],
  ]) {
    const manual = await invoke(all, discover, { task, locale });
    assert.match(manual, /Outlook/);
    assert.doesNotMatch(manual, /mail\.|intentId/);
  }
  const drafts = grant("mail.createDraft");
  const list = await invoke(drafts);
  assert.deepEqual(list[1].inputSchema.properties.topic.enum, ["mail.drafts"]);
  const page = await invoke(drafts, discover, { topic: "mail.drafts" });
  assert.match(page, /mail\.createDraft\(/);
  assert.doesNotMatch(page, /mail\.editDraft|mail\.move|mail\.createReply|mail\.send/);
  assert.match(await invoke(drafts, discover, { task: "Edit a draft" }), /Edit existing drafts off/);
  const denied = await invoke(drafts, discover, { op: "mail.editDraft" });
  assert.deepEqual(denied, await invoke(drafts, discover, { op: "mail.unknown" }));
});

test("proposal and receipt modes are disjoint, account-bound and never dispatch a send", async t => {
  const invoke = fixture(t);
  const grantA = grant("mail.send");
  const detail = await invoke(grantA, discover, { op: "mail.send" });
  assert.match(detail, /manually in Outlook/);
  const example = JSON.parse(detail.split("example ")[1]);
  const { rev, op, args, intentId } = example;
  const receipt = { status: intentId };
  const read = grant("mail.read");
  assert.equal((await invoke(read))[2].inputSchema.properties.intentId, undefined);
  assert.equal((await invoke(read, execute, { ...example, rev: read.rev })).isError, true);
  assert.equal((await invoke(grantA, execute, example, true)).isError, true);
  for (const input of [
    { ...example, rev: "stale" }, { rev, op, args }, { ...example, cursor: opaque() },
    { ...example, intentId: crypto.randomUUID() }, { ...example, account: "other" },
    { ...example, args: { ...args, draftId: "draft" } }, { ...example, op: "mail.get" },
    { ...example, ...receipt }, { ...receipt, rev }, { ...receipt, args }, { ...receipt, op },
  ]) assert.equal((await invoke(grantA, execute, input)).isError, true);
  assert.equal((await invoke(grantA, execute, receipt)).status, "Unavailable");
  const proposal = await invoke(grantA, execute, example);
  assert.equal(proposal.status, "Proposed");
  assert.equal(proposal.intentId, intentId);
  assert.ok(proposal.approvalUrl.startsWith(issuer + "/approve?ticket="));
  assert.deepEqual(await invoke(grantA, execute, receipt, true), { status: "Proposed", intentId });
  const grantB = grant("mail.send");
  const unknown = await invoke(grantB, execute, { status: newIntentId() });
  const foreign = await invoke(grantB, execute, receipt);
  assert.equal(foreign.status, "Unavailable");
  assert.deepEqual(foreign, { ...unknown, intentId });
  assert.equal((await invoke(grantB, execute, example)).isError, true);
});
