import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { baseScopes, delegatedScopes, operations, plan, rights, routes } from "../src/mail.ts";

test("all reviewed mail routes agree with the pinned catalog", () => {
  const lock = JSON.parse(readFileSync(import.meta.dirname + "/../openapi.lock", "utf8"));
  const selected = lock.selected.filter((step: { path: string }) => step.path !== "/me")
    .map(({ version, method, path, operationId }: typeof routes[number]) => ({ version, method, path, operationId }));
  assert.deepEqual(routes, selected);
  assert.deepEqual(baseScopes, ["User.Read"]);
  assert.deepEqual(delegatedScopes, ["User.Read", "Mail.Read"]);
});

test("every discoverable operation is an Outlook read with a closed argument schema", () => {
  assert.equal(new Set(operations.map(operation => operation.op)).size, 8);
  assert.equal(operations.length, 8);
  for (const { op, right, label, args, signature, result, js, source, effect } of operations) {
    assert.equal(right, rights[0].id);
    assert.equal(source, "Outlook");
    assert.equal(effect, "read");
    assert.equal(args.additionalProperties, false);
    assert.deepEqual(Object.keys(label), ["en", "es", "ja"]);
    assert.ok(signature.startsWith(op + "(") && signature.endsWith(" -> " + result));
    assert.ok(js.startsWith(`"${op}"(args:`) && js.endsWith(`Promise<${result}>`));
    assert.throws(() => plan(op, { account: "other" }), { message: "invalid_arguments" });
  }
});
