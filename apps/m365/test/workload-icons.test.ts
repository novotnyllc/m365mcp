import assert from "node:assert/strict";
import test from "node:test";
import { pickerChevron, workloadIcon } from "../src/workload-icons.ts";

test("picker uses distinct, decorative Fluent glyphs with static inline paths", () => {
  const groups = ["mail", "calendar", "people", "tasks", "teams", "meetings", "files", "excel", "sharepoint", "onenote", "generic"];
  const icons = groups.map(workloadIcon);
  assert.equal(new Set(icons).size, groups.length);
  for (const svg of [...icons, pickerChevron]) {
    const size = svg === pickerChevron ? 16 : 24;
    assert.ok(svg.includes(`width="${size}" height="${size}" viewBox="0 0 ${size} ${size}"`));
    assert.match(svg, /^<svg class="(?:workload-icon|pick-arrow)" aria-hidden="true" [^>]*fill="currentColor"><path d="[Mm][a-zA-Z0-9., -]+"\/><\/svg>$/);
  }
});

test("only known workload keys select a glyph and arbitrary input stays out of SVG", () => {
  assert.equal(workloadIcon("mail.read"), workloadIcon("mail"));
  for (const id of ["", "constructor", "__proto__", '"><script>', "mailbox", "unknown.read"]) {
    assert.equal(workloadIcon(id), workloadIcon("generic"));
  }
});
