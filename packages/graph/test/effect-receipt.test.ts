import assert from "node:assert/strict";
import { test } from "node:test";
import { effectReceipt, receiptRevision } from "../src/effect-receipt.ts";
import { extraChanges } from "../src/registry.ts";
import { effectRights, mailTransportRevision } from "../src/mail-effects.ts";

const url = "https://graph.microsoft.com/v1.0/me/onenote/pages/one/content";
function empty(status: number, fields: object = {}, headers?: Record<string, string>) {
  return Object.defineProperties(new Response(null, { status, headers }),
    Object.fromEntries(Object.entries(fields).map(([name, value]) => [name, { value }])));
}

for (const status of [202, 204] as const) {
  test(status + " requires an exact, unambiguous acknowledgment and never establishes completion", async () => {
    for (const response of [empty(status), empty(status, { url }, { "Content-Length": "0" })]) {
      assert.deepEqual(await effectReceipt(response, url, status), { status: "Accepted" });
    }
    const contradictions: Record<string, string>[] = [
      { "Content-Length": "1" }, { "Content-Length": "0, 0" }, { "Content-Length": "00" },
      { "Transfer-Encoding": "chunked" }, { "Content-Range": "bytes 0-1/2" }, { Trailer: "X-Data" },
      { "Content-Encoding": "gzip" },
    ];
    for (const headers of contradictions) {
      assert.deepEqual(await effectReceipt(empty(status, {}, headers), url, status), { status: "Unknown" });
    }
    for (const response of [
      empty(status, { redirected: true }), empty(status, { url: url + "?other" }), empty(status, { bodyUsed: true }),
      empty(status, { body: new Response("unexpected").body }), empty(status === 204 ? 202 : 204),
      empty(200), empty(201), empty(307), empty(503), empty(412, { url: url + "/wrong" }),
      empty(403, { redirected: true }),
    ]) assert.deepEqual(await effectReceipt(response, url, status), { status: "Unknown" });
    assert.deepEqual(await effectReceipt(empty(412), url, status), { status: "Rejected", conflict: true });
    assert.deepEqual(await effectReceipt(empty(403), url, status), { status: "Rejected" });
  });
}

test("only recall may acknowledge a 202 with server details and only on its original route", async () => {
  const details = () => new Response("server details", { status: 202 });
  assert.deepEqual(await effectReceipt(details(), url, 202), { status: "Unknown" });
  assert.deepEqual(await effectReceipt(details(), url, "recall"), { status: "Accepted" });
  assert.deepEqual(await effectReceipt(empty(202, { url: url + "/other" }), url, "recall"), { status: "Unknown" });
  assert.deepEqual(await effectReceipt(empty(204), url, "recall"), { status: "Unknown" });
  assert.deepEqual(await effectReceipt(new Response("", { status: 202 }), url, 202), { status: "Accepted" });
});

test("only changed receipt contracts carry the new transport revision and generic signatures omit IDs", () => {
  assert.equal(receiptRevision, "graph:change-receipt:v2");
  for (const { operation, transport } of extraChanges) {
    const { op } = operation;
    const pinned = JSON.parse(transport.preconditions);
    const affected = [202, 204].includes(pinned.status) || /^(tasks|people|mail)\./.test(op) ||
      ["calendar.snoozeReminder", "calendar.dismissReminder", "files.xlsx.createInRoot"].includes(op) ||
      /^files\.(text|docx|pptx)\.(create|replace)InRoot$/.test(op);
    assert.equal(pinned.receiptRevision, affected ? receiptRevision : undefined, op);
    assert.doesNotMatch(operation.result, /\bid\??:/, op);
    assert.ok(operation.signature.endsWith(" -> " + operation.result), op);
  }
  for (const { id } of effectRights) {
    assert.equal(JSON.parse(mailTransportRevision(id)).includes(receiptRevision), id === "mail.send", id);
  }
});
