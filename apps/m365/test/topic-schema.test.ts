import assert from "node:assert/strict";
import { test } from "node:test";
import { topicSchema } from "../src/tools.ts";

test("topic hints cap UTF-8 bytes without excluding authorized topics", () => {
  const small = ["mail.messages", "mail.folders"];
  const key = { type: "string", minLength: 1, maxLength: 128 };
  assert.deepEqual(topicSchema(small), { ...key, enum: small });
  assert.ok("enum" in topicSchema(["a".repeat(124)]));
  assert.deepEqual(topicSchema(["a".repeat(125)]), key);
  assert.deepEqual(topicSchema(["表".repeat(42)]), key);
  assert.deepEqual(topicSchema(Array.from({ length: 300 }, (_, n) => "topic." + n)), key);
});
