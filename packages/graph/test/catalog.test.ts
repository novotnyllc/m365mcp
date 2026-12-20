import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { delegatedScopes, discover } from "../src/catalog.ts";

test("the 54 published delegated scopes are unchanged and exclude identity-only permissions", () => {
  assert.equal(new Set(delegatedScopes).size, 54);
  assert.deepEqual(delegatedScopes.filter(s => !s.includes(".")), []);
  assert.equal(createHash("sha256").update(JSON.stringify(delegatedScopes.toSorted())).digest("hex"),
    "9a9bc9e88383856dfe6d21856379f2abf768733f10044734ab3dee09fbb58175");
});

test("discovery offers native examples and scope hints across both versions of ten areas", () => {
  for (const version of ["v1.0", "beta"]) {
    const rows = discover(version);
    assert.deepEqual([...new Set(rows.map(r => r.area))].sort(),
      ["calendar", "excel", "files", "mail", "meetings", "onenote", "people", "sharepoint", "tasks", "teams"]);
    for (const r of rows) {
      assert.ok(r.path.startsWith("/" + version + "/"));
      assert.ok(r.scopes.length && r.scopes.every(scope => delegatedScopes.includes(scope)));
      assert.ok(r.summary && r.method);
    }
    assert.equal(new Set(rows.map(r => r.method + " " + r.path)).size, rows.length);
  }
});

test("discovery matches native paths, methods and words without requiring permission", () => {
  assert.equal(discover("GET /v1.0/me/messages")[0]?.path, "/v1.0/me/messages");
  assert.equal(discover("/beta/me/sendMail")[0]?.method, "POST");
  assert.deepEqual(discover("mail.send reply")[0]?.scopes, ["Mail.Send"]);
  assert.equal(discover("teams chat post").some(e => e.path.includes("/chats/")), true);
  assert.deepEqual(discover("nomatchforanyexample"), []);
  assert.throws(() => discover("x".repeat(257)), { code: "invalid_arguments" });
});
