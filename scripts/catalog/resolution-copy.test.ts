import assert from "node:assert/strict";
import test from "node:test";
import type { Source } from "./families.ts";
import { copyAliases, copyFolder, copyLookup, copyMessage } from "./resolution-copy.ts";

test("copy requires both locked GET selectors under independent read authority", () => {
  const message: Source = { id: copyMessage, version: "v1.0", kind: "operation", method: "GET", path: "/me/messages/{message-id}",
    operationId: "me.GetMessages", topic: "Mail", subgroup: "messages", documentation: ["message-get"],
    scopes: ["Mail.Read"], body: false, selector: "me", grouped: [], parameters: [], unusual: false };
  const folder = { ...message, id: copyFolder, operationId: "me.GetMailFolders",
    path: "/me/mailFolders/{mailFolder-id}", documentation: ["mailfolder-get"] };
  for (const row of [message, folder]) {
    assert.equal(copyLookup(row.id, [message, folder]).source, row);
    assert.throws(() => copyLookup(row.id, [row, row]));
    for (const change of [{ scopes: ["Mail.ReadWrite"] }, { method: "POST" }, { path: "/me/messages" },
      { operationId: "me.ListMessages" }, { documentation: [] }, { version: "beta" }]) {
      assert.throws(() => copyLookup(row.id, [{ ...row, ...change }]));
    }
  }
  assert.throws(() => copyLookup("v1.0:me.ListMessages", []));
  assert.throws(() => copyAliases("| deleteditems | msgfolderroot |"));
});

test("copy cannot reuse the move approval or omit the post-copy read", async () => {
  const { copyProof } = await import("./resolution-copy.ts");
  const input = { id: "mail.copy", authority: "mail.copy", role: "change" as const, effect: "write",
    target: "me", method: "POST", version: "v1.0" as const, operationId: "me.messages.message.copy",
    scope: "Mail.ReadWrite", path: "/me/messages/{message-id}/copy", documentation: "message-copy", paging: "single",
    projection: '{"status":"Completed"}', preflights: [], preconditions: JSON.stringify({
      status: 201, receiptRevision: "graph:change-receipt:v2", args: { type: "object", additionalProperties: false },
    }) };
  assert.throws(() => copyProof(input), /unverified message copy/);
  assert.throws(() => copyProof({ ...input, authority: "mail.move" }), /unverified message copy/);
});

test("copy proof pins metadata-only acceptance and rejects the superseded completion contract", async () => {
  const { copyProof } = await import("./resolution-copy.ts");
  const { trustedChanges } = await import("./resolution.ts");
  const { copy } = await import("../../packages/graph/src/changes/mail-actions.ts");
  const [item] = trustedChanges([copy], []);
  assert.ok(item);
  assert.equal(copyProof(item).effect, "copy");
  assert.throws(() => copyProof({ ...item, projection: JSON.stringify({ status: "Completed" }) }));
  const policy = JSON.parse(item.preconditions);
  for (const patch of [{ revision: "1" }, { assurance: undefined }, { assurance: "complete" }, { status: 202 }]) {
    assert.throws(() => copyProof({ ...item, preconditions: JSON.stringify({ ...policy, ...patch }) }));
  }
});
