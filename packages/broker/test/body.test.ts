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

const roles = {
  request(body: ReadableStream<Uint8Array>) {
    const init = { method: "POST", body, duplex: "half" };
    return new Request("https://example.test/", init);
  },
  response: (body: ReadableStream<Uint8Array>) => new Response(body),
};

for (const [role, message] of Object.entries(roles)) {
  test(`${role} stops on the first empty chunk without another read`, async () => {
    for (const prefix of [false, true]) {
      let reads = 0;
      let cancelled = 0;
      const emptyAt = prefix ? 2 : 1;
      const body = new ReadableStream<Uint8Array>({
        pull(controller) {
          ++reads;
          if (reads > emptyAt) controller.close();
          else controller.enqueue(reads === emptyAt ? new Uint8Array(0) : new TextEncoder().encode("{}"));
        },
        cancel() { ++cancelled; },
      }, { highWaterMark: 0 });
      await assert.rejects(boundedText(message(body), 2), /Empty body chunk/);
      assert.equal(reads, emptyAt);
      assert.equal(cancelled, 1);
    }
  });

  test(`${role} byte limit bounds positive reads even when every chunk has one byte`, async () => {
    let reads = 0;
    let cancelled = false;
    const body = new ReadableStream<Uint8Array>({
      pull(controller) { ++reads; controller.enqueue(Uint8Array.of(97)); },
      cancel() { cancelled = true; },
    }, { highWaterMark: 0 });
    await assert.rejects(boundedText(message(body), 3), /too large/);
    assert.equal(reads, 4);
    assert.ok(cancelled);
  });

  test(`${role} stalled after valid JSON cannot succeed at the deadline`, async t => {
    t.mock.timers.enable({ apis: ["setTimeout"] });
    let cancelled = false;
    const waiting = Promise.withResolvers<void>();
    const body = new ReadableStream<Uint8Array>({
      start(controller) { controller.enqueue(new TextEncoder().encode("{}")); },
      pull() { waiting.resolve(); },
      cancel() { cancelled = true; },
    }, { highWaterMark: 0 });
    const read = boundedText(message(body), 2);
    await waiting.promise;
    t.mock.timers.tick(9_999);
    assert.equal(cancelled, false);
    t.mock.timers.tick(1);
    await assert.rejects(read, /timeout/);
    assert.ok(cancelled);
  });
}
