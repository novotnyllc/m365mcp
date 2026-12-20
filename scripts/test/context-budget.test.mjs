import assert from "node:assert/strict";
import test from "node:test";
import { measure } from "./context-budget.mjs";

test("two-account mail retrieval and complete JSON-RPC costs", async () => {
  const report = await measure();
  const { retrieval, exactLabels, startup, profiles, journeys, optionalProfiles, proposal } = report;
  assert.ok(!/ticket=|approvalUrl|intentId|[0-9a-f]{8}-[0-9a-f]{4}-7[0-9a-f]{3}-/i.test(JSON.stringify(report)));
  assert.deepEqual(proposal.warm.frames.map(frame => frame.method), [
    "microsoft365_discover", "microsoft365_discover", "microsoft365_execute", "microsoft365_execute",
  ]);
  assert.equal(retrieval.length, 12);
  assert.deepEqual(exactLabels.map(row => [row.locale, row.first]), [
    ["en", 13], ["es", 13], ["ja", 13], ["en", 8], ["es", 8], ["ja", 8],
  ]);
  assert.equal(journeys.length, 6);
  const tokens = frames => frames.reduce((n, frame) => n + frame.request.tokens + frame.response.tokens, 0);
  assert.equal(optionalProfiles.tokens, tokens(profiles));
  for (const tenant of ["Northwind", "Contoso"]) {
    const [cold, warm, stale] = journeys.filter(row => row.tenant === tenant);
    assert.equal(cold.throughAnswer.tokens - warm.throughAnswer.tokens, tokens(startup));
    assert.equal(cold.withBothProfiles.tokens - cold.throughAnswer.tokens, tokens(profiles));
    assert.equal(stale.throughAnswer.tokens - warm.throughAnswer.tokens, tokens(stale.frames.slice(0, 1)));
    assert.ok(warm.throughAnswer.tokens > tokens(warm.frames));
  }
});
