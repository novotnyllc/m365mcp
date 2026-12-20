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
