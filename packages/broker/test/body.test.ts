import assert from "node:assert/strict";
import test from "node:test";
import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";

test("JSON counts decoded keys per object, excluding punctuation in escaped strings", () => {
  const example = [{ key: '"\\":{:[' }, { key: { key: "ok" } }];
  assert.deepEqual(parseUniqueJSON(JSON.stringify(example)), example);
  for (const text of ['{"a":1,"a":2}', '{"a":1,"\\u0061":2}', '[{"key":{},"key":{"x":"a:b"}}]']) {
    assert.throws(() => parseUniqueJSON(text), /Duplicate key/);
  }
  assert.throws(() => parseUniqueJSON('{"x":true}{}'));
  assert.throws(() => parseUniqueJSON('[1e400]'), /Non-finite/);
  assert.throws(() => parseUniqueJSON("[".repeat(10000) + "]".repeat(10000)), /too deep/);
});

test("bounds UTF-8 bytes across chunks independently of Content-Length", async () => {
  const stream = () => new Response(new ReadableStream({
    start(controller) {
      controller.enqueue(Uint8Array.of(0xc3));
      controller.enqueue(Uint8Array.of(0xa9));
      controller.close();
    },
  }), { headers: { "Content-Length": "1" } });
  assert.equal(await boundedText(stream(), 2), "é");
  await assert.rejects(boundedText(stream(), 1), /too large/);
  await assert.rejects(boundedText(new Response("ok", { headers: { "Content-Length": "3" } }), 2), /too large/);
  await assert.rejects(boundedText(new Response(Uint8Array.of(0xc3)), 2), TypeError);
  await assert.rejects(boundedText(new Response(null), 1), /Missing body/);
});

test("a stalled stream ending in a valid JSON prefix cannot succeed on timeout", async t => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  let cancelled = false;
  const body = new ReadableStream({
    start(controller) { controller.enqueue(new TextEncoder().encode("{}")); },
    cancel() { cancelled = true; },
  });
  const read = boundedText(new Response(body), 2);
  await Promise.resolve();
  t.mock.timers.tick(10_000);
  await assert.rejects(read, /timeout/);
  assert.ok(cancelled);
});
