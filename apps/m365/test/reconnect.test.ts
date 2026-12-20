import assert from "node:assert/strict";
import { test } from "node:test";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { programRight } from "../src/program-policy.ts";
import { renderChoices } from "../src/consent.ts";
import { localizedLabel } from "../src/discovery.ts";

test("fresh consent starts off and replacement reflects only the proven selection", () => {
  const identity = { tid: "t", oid: "o", name: "Example" };
  for (const language of ["en", "es-ES", "ja"]) {
    const context = { selected: [], pending: [], language: language + ",en;q=0.5" };
    const fresh = renderChoices(identity, rights, context);
    assert.ok(fresh.includes(localizedLabel(rights[0], language)));
    assert.match(fresh, /name="right" value="mail.read"/);
    assert.doesNotMatch(fresh, /checked/);
    assert.match(fresh, /Mail\.Read/);
    const combined = renderChoices(identity, [...rights, programRight], { ...context, selected: ["mail.read"] });
    assert.ok(combined.includes(localizedLabel(programRight, language)));
    assert.match(combined, /value="mail\.programs">/);
    assert.doesNotMatch(combined, /<code><\/code>/);
    assert.doesNotMatch(renderChoices(identity, [programRight], context), /mail\.programs/);
    const retained = renderChoices(identity, rights, { ...context, selected: ["mail.read"] });
    assert.match(retained, /value="mail.read" checked/);
    const pending = renderChoices(identity, [], { ...context, pending: rights });
    assert.ok(pending.includes(localizedLabel(rights[0], language)));
    assert.doesNotMatch(pending, /<input/);
  }
  const malformed = { ...rights[0], id: '" checked="', label: "<script>", description: "<img>" };
  assert.doesNotMatch(renderChoices(identity, [malformed], { selected: [], pending: [], language: null }),
    /<script|<img|checked="/);
});
