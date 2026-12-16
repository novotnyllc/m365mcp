// Supply the two-listener capture from pinned-upstream.mjs. Never use a live tenant.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { gzipSync } from "node:zlib";
import { encode } from "gpt-tokenizer/encoding/o200k_base";

export function measure(value) {
  const json = JSON.stringify(value);
  return { bytes: Buffer.byteLength(json), gzip: gzipSync(json).length, tokens: encode(json).length };
}

export function baseline(full, reads) {
  const {groups} = JSON.parse(readFileSync(new URL("../../infra/m365-permissions.json", import.meta.url)));
  const profiles = {
    full: [379, full, () => true, true],
    read: [191, reads, () => true, false],
    standardRead: [185, reads, g => !g.requiresAll, false],
    standardWrite: [367, full, g => !g.requiresAll, true],
    mail: [12, reads, g => g.id === "mail", false],
    mailCalendarWrite: [45, full, g => ["mail", "calendars"].includes(g.id), "calendars"],
  };
  const report = {};
  for (const [id, [expected, tools, include, write]] of Object.entries(profiles)) {
    const names = groups.filter(include).flatMap(g => [
      ...g.read?.tools ?? [], ...(write === true || write === g.id ? g.write?.tools ?? [] : []),
    ]).sort();
    const visible = tools.filter(t => names.includes(t.name));
    assert.deepEqual(visible.map(t => t.name).sort(), names);
    assert.equal(visible.length, expected);
    report[id] = { count: expected, ...measure(visible) };
  }
  return report;
}

if (import.meta.main) {
  const listeners = JSON.parse(readFileSync(process.argv[2]));
  console.table(baseline(...listeners));
}
