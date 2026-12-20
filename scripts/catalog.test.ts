import assert from "node:assert/strict";
import { test } from "node:test";
import { inventory, verify } from "./catalog.ts";

const yaml = `info: {version: beta}
paths:
  '/me/messages/{message-id}':
    parameters: []
    get: {operationId: me.GetMessages}
    delete: {operationId: me.DeleteMessages}
  /me/mailFolders/importMime:
    post: {operationId: me.ImportMime}
components:
  schemas:
    message:
      properties:
        id: {type: string}
        subject: {type: string}
`;
const selected = {
  version: "beta", path: "/me/messages/{message-id}", method: "GET",
  operationId: "me.GetMessages", documentation: "message-get", reason: "fixture",
};
const policy = {
  selected: [selected],
  excluded: [{ method: "POST", suffix: "/importMime", reason: "out of scope" }],
};
const pages = new Map([
  ["message-get", "```http\nGET /me/messages/{id}?$select=id\n```"],
  ["message-recall", "``` http\nPOST /me/mailFolders/sentitems/messages/{id}/recall\n```"],
  ["unknown", "No machine-readable request."],
]);
function scan(source = yaml, rules = policy, docs = pages) {
  const rows: object[] = [];
  const summary = inventory("beta", source, docs, rules, row => rows.push(row));
  return { rows, summary };
}

test("inventory counts each verb and keeps undocumented equivalence out of the allowlist", () => {
  const { rows, summary } = scan();
  assert.deepEqual(summary, {
    contract: summary.contract, paths: 2, operations: 3, allow: 1, review: 1, excluded: 1,
    pages: 3, pagesForReview: 2, unmatched: 1, unparsed: 1,
  });
  assert.deepEqual(rows[4], {
    version: "beta", documentation: "message-recall", status: "review",
    missing: ["POST /me/mailFolders/sentitems/messages/{}/recall"], unparsed: false,
  });
});

test("contract detects fields and verbs but ignores mapping order", () => {
  const original = scan().summary.contract;
  const reversed = yaml.replace(/( +id: .*\n)( +subject: .*\n)/, "$2$1");
  assert.notEqual(yaml, reversed);
  assert.equal(scan(reversed).summary.contract, original);
  assert.notEqual(scan(yaml + "        from: {type: string}\n").summary.contract, original);
  const changed = scan(yaml.replace("    delete:", "    head: {operationId: me.Head}\n    delete:"));
  assert.notEqual(changed.summary.contract, original);
  assert.equal(changed.summary.review, 2);
});

test("drift, ambiguous routes, missing evidence and excluded selections fail closed", () => {
  assert.throws(() => verify(Buffer.from("abc"), { sha256: "invalid" }), /SHA-256/);
  assert.throws(() => verify(Buffer.from("abc"), {
    sha256: "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", blob: "wrong",
  }), /Git blob/);
  assert.throws(() => scan(yaml.replace("get:", "fetch:")), /unsupported/);
  assert.throws(() => scan(yaml.replace("me.DeleteMessages", "me.GetMessages")), /duplicate/);
  assert.throws(() => scan(yaml.replace("me.GetMessages", "me.Other")), /me.Other/);
  assert.throws(() => scan(yaml.replace("get:", "put:")), /missing or duplicate/);
  assert.throws(() => scan(yaml, policy, new Map()), /missing page/);
  assert.throws(() => scan(yaml, policy, new Map([["message-get", ""]])), /missing documented/);
  assert.throws(() => scan(yaml, { ...policy, selected: [{
    ...selected, path: "/me/mailFolders/importMime", method: "POST", operationId: "me.ImportMime",
  }] }), /excluded route/);
});
