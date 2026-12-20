import assert from "node:assert/strict";
import test from "node:test";
import { profileLabels } from "../src/profile.ts";

const identity = { tid: "tenant", oid: "owner", name: "Signed user", email: "claim@example.test", nickname: "Approved" };

test("display projection drops identity keys and unsafe or overlong labels", () => {
  assert.deepEqual(profileLabels(identity), { name: identity.name, email: identity.email, nickname: identity.nickname });
  for (const bad of ["x\u202ey", "x\ny", "<script>", "x".repeat(81), 1]) {
    assert.deepEqual(profileLabels({ name: bad, email: "x\ny@example.test", nickname: bad }), {});
  }
});
