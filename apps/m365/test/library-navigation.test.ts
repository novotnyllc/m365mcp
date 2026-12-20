import assert from "node:assert/strict";
import test from "node:test";
import { navigationReads } from "@m365mcp/graph/src/reads/file-locations.ts";
import { evidenceReads, extraReads } from "@m365mcp/graph/src/registry.ts";
import { describeChoice } from "../src/consent.ts";
import { programSupported } from "../src/program-policy.ts";
import { readChoices } from "../src/read-choices.ts";
import { release } from "../src/release-selection.ts";

test("library navigation has localized, independent metadata choices available only through direct grants", () => {
  const reviewed = readChoices(navigationReads);
  assert.equal(reviewed.length, 9);
  for (const contract of navigationReads) {
    const { id } = contract.right;
    assert.ok(evidenceReads.includes(contract));
    assert.ok(extraReads.includes(contract) && release.reads.includes(contract));
    assert.ok(!release.programReads.includes(contract));
    assert.equal(programSupported(contract), false);
    const choice = reviewed.find(c => c.id === id)!;
    assert.ok(choice.readChoice.separate && !choice.readChoice.content);
    assert.deepEqual(choice.scopes, ["Files.Read"]);
    assert.equal(choice.readChoice.topic, id.slice(0, id.lastIndexOf(".")));
    assert.equal(choice.requiresAny?.length, id.endsWith(".browse") ? 2 : 3);
  }
  for (const [locale, exclusion] of [["en", /No file contents or sharing links/],
    ["es", /No se incluyen contenidos ni enlaces/], ["ja", /内容や共有リンクは取得しません/]] as const) {
    const choices = reviewed.map(right => describeChoice(right, locale));
    assert.equal(new Set(choices.map(c => c.label)).size, 9);
    for (const choice of choices) assert.match(choice.description, exclusion);
  }
});
