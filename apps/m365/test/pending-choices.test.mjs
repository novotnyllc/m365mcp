import assert from "node:assert/strict";
import test from "node:test";
import { pendingCalendarReads } from "@m365mcp/graph/src/reads/calendar.ts";
import { evidenceReads, extraReads } from "@m365mcp/graph/src/registry.ts";
import { describeChoice } from "../src/consent.ts";
import { readChoices } from "../src/read-choices.ts";
import { compileSelection } from "../src/registration.ts";
import { release } from "../src/release-selection.ts";

const pending = [...pendingCalendarReads];
const content = new Set(["calendar.personal.reminders"]);

test("evidence-only reads have independent choices but cannot enter grants or guest programs", () => {
  const choices = readChoices(pending);
  for (const read of pending) {
    const id = read.right.id;
    assert.ok(evidenceReads.includes(read), id);
    for (const group of [extraReads, release.reads, release.programReads]) {
      assert.equal(group.some(item => item.right.id === id), false, id);
    }
    assert.throws(() => compileSelection({ reads: [...extraReads, read], changes: [] }), /Unreviewed registration/);
    const right = choices.find(item => item.id === id);
    assert.equal(right.readChoice.separate, true, id);
    assert.equal(Boolean(right.readChoice.content), content.has(id), id);
    const details = ["en", "es", "ja"].map(locale => describeChoice(right, locale));
    for (const key of ["label", "description"]) {
      assert.equal(new Set(details.map(record => record[key])).size, 3, id);
      assert.ok(details.every(record => record[key]?.length), id);
    }
  }
});
