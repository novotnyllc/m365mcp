import assert from "node:assert/strict";
import test from "node:test";
import { fixture as brokerFixture } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes, delegatedScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, renderChoices } from "../src/consent.ts";
import { programRight } from "../src/program-policy.ts";

const all = [...rights, programRight];

function fixture(t, policy = {}) {
  const f = brokerFixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, {
    baseScopes, rights: all, audience: "https://graph.microsoft.com", renderChoices, choiceAssets,
  });
  Object.assign(f.tenant, {
    rights: all.map(r => r.id), approved: delegatedScopes, reviewed: delegatedScopes, ...policy,
  });
  f.restart();
  return f;
}

for (const [reason, policy] of [
  ["ineligible", { rights: ["mail.send", "mail.programs"] }],
  ["pending", { approved: delegatedScopes.filter(scope => scope !== "Mail.Read") }],
]) {
  test(`a hidden JavaScript choice cannot be submitted when Read mail is ${reason}`, async t => {
    const f = fixture(t, policy);
    const page = await f.choices();
    const html = await page.clone().text();
    assert.ok(html.includes('value="mail.send"'));
    assert.ok(!html.includes('value="mail.programs"'));
    const forged = await f.consent(page, ["mail.send", "mail.programs"]);
    assert.equal(forged.status, 400);
    assert.equal(forged.headers.has("Location"), false);
    const { access_token } = await f.connect(["mail.send"]);
    const { eligible, rights } = await (await f.call(access_token)).json();
    assert.deepEqual(rights, ["mail.send"]);
    assert.ok(!Object.hasOwn(eligible, "mail.programs"));
  });
}

test("JavaScript alone stays a separate opt-in when Read mail is eligible", async t => {
  const f = fixture(t);
  const { access_token } = await f.connect(["mail.programs"]);
  const { eligible, rights } = await (await f.call(access_token)).json();
  assert.deepEqual(rights, ["mail.programs"]);
  assert.equal(eligible["mail.read"], "off");
});
