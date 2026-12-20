import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { effectRoutes, effectOperations, effectRights } from "../src/mail-effects.ts";
import { profileRoutes } from "../src/profile.ts";
import { baseScopes, delegatedScopes, operations, plan, rights, routes } from "../src/mail.ts";

test("sign-in and mail stay disjoint and match the pinned catalog", () => {
  const lock = JSON.parse(readFileSync(import.meta.dirname + "/../openapi.lock", "utf8"));
  const selected = lock.selected.map(({ purpose, version, method, path, operationId }: Record<string, string>) =>
    ({ purpose, version, method, path, operationId }));
  assert.deepEqual(selected, [
    ...profileRoutes.map(({ version, method, path, operationId }) => ({ purpose: "sign-in", version, method, path, operationId })),
    ...routes.map(route => ({ purpose: "mail", ...route })),
    ...effectRoutes.map(route => ({ purpose: "mail-effect", ...route })),
  ]);
  assert.deepEqual(lock.selected.filter((entry: { purpose: string }) => entry.purpose === "mail-effect")
    .map((entry: { scope: string }) => entry.scope), [...effectRights.flatMap(right => right.scopes), "Mail.ReadWrite"]);
  assert.deepEqual(effectOperations.map(operation => operation.right), effectRights.map(right => right.id));
  assert.deepEqual(baseScopes, ["User.Read"]);
  assert.deepEqual(delegatedScopes, ["User.Read", "Mail.Read"]);
});

test("every read operation is an Outlook read with a closed argument schema", () => {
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
