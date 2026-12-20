import assert from "node:assert/strict";
import test from "node:test";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { booleanCalculations, calculations, dateCalculations, textCalculations } from "@m365mcp/graph/src/reads/excel.ts";
import { textFunctions } from "@m365mcp/graph/src/text-functions.ts";
import { choiceAssets, describeChoice, renderChoices, review } from "../src/consent.ts";
import { contentProjection } from "../src/content-policy.ts";
import { readChoices } from "../src/read-choices.ts";
import { locales, release } from "../src/release-selection.ts";

const prerequisites = ["files.drives.list", "files.drive.root.children.list"];
const roots = release.rights.filter(right => prerequisites.includes(right.id));
const series = [...calculations, ...booleanCalculations];

test("Boolean calculators require a separate choice even alongside every numeric function", async t => {
  const catalog = [...roots, ...readChoices(series)];
  for (const language of locales) {
    const html = renderChoices({}, catalog, { language, selected: [], pending: [] });
    assert.match(html, /true or false|verdadero o falso|真偽値/);
    assert.match(html, /Files\.ReadWrite/);
    assert.equal(html.match(/aria-describedby="pick-impact-excel.functions"/g)?.length, series.length);
    assert.equal(html.match(/data-access="individual"/g)?.length, series.length);
    assert.doesNotMatch(html, /<input[^>]+\schecked\b/);
  }
  const selected = [...prerequisites, ...calculations.map(read => read.right.id)];
  const f = fixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, { rights: catalog, choiceAssets, renderChoices, describeChoice, review });
  Object.assign(f.tenant, { rights: catalog.map(r => r.id), reviewed: release.delegatedScopes, approved: release.delegatedScopes });
  f.restart();
  const account = await f.connect(selected);
  assert.deepEqual((await (await f.call(account.access_token)).json()).rights.sort(), selected.toSorted());
});

test("text results need a reviewed output name and an individual content choice", () => {
  const results = { text: "string", number: "number", boolean: "boolean" };
  for (const [name, { result }] of Object.entries(textFunctions)) {
    const id = "excel.functions." + name;
    const projection = JSON.stringify({ value: { nullable: results[result] }, error: { nullable: "string" } });
    assert.equal(contentProjection(id, projection, true), result === "text");
    if (result === "text") {
      assert.throws(() => contentProjection(id, projection), /Separate content/);
      assert.throws(() => contentProjection(id, '{"value":"number"}', true), /Content projection changed/);
    } else assert.throws(() => contentProjection(id, '{"value":"string"}', true), /Unreviewed/);
  }
  assert.throws(() => contentProjection("excel.functions.unknown", '{"value":"string"}', true), /Unreviewed/);
});

const added = [...booleanCalculations, ...dateCalculations, ...textCalculations];

test("typed functions disclose their exact payload class and preserve individual consent", async t => {
  assert.deepEqual([booleanCalculations.length, dateCalculations.length, textCalculations.length], [18, 43, 54]);
  assert.ok(!added.some(r => r.right.id === "excel.functions.days360"));
  const rows = readChoices(added);
  assert.equal(rows.filter(r => r.readChoice.content).length, 39);
  const catalog = [...roots, ...rows];
  for (const language of locales) {
    const html = renderChoices({}, catalog, { language, selected: [], pending: [] });
    for (const [topic, count] of [["excel.functions", 18], ["excel.functions.dates", 43], ["excel.functions.text", 54]]) {
      const series = html.split('id="pick-impact-' + topic + '"')[1]?.split("</details>")[0];
      assert.ok(series);
      assert.equal(series.match(/data-access="individual"/g)?.length, count);
      assert.equal(series.split('aria-describedby="pick-impact-' + topic + '"').length - 1, count);
      assert.doesNotMatch(series, /data-preset|\schecked\b/);
      assert.match(series, /Files\.ReadWrite/);
      if (topic.endsWith(".text")) {
        assert.match(series, /256/);
        assert.match(series, /untrusted|confianza|信頼できない/);
      }
      if (topic.endsWith(".dates")) assert.match(series, /1900.*1904/);
    }
    for (const right of rows) {
      const { description } = describeChoice(right, language);
      assert.match(description, /Files\.ReadWrite/);
      const name = right.id.slice("excel.functions.".length);
      assert.equal(right.readChoice.content, textFunctions[name]?.result === "text");
      assert.equal(/untrusted|confianza|信頼できない/.test(description), right.readChoice.content);
      assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
      assert.equal(right.effect, "read");
    }
  }
  const listed = "excel.functions.upper";
  const selected = [...prerequisites, listed];
  const f = fixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, { rights: catalog, choiceAssets, renderChoices, describeChoice, review });
  Object.assign(f.tenant, { rights: catalog.map(r => r.id), reviewed: release.delegatedScopes, approved: release.delegatedScopes });
  f.restart();
  const grant = await f.connect(selected);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), selected.toSorted());
});
