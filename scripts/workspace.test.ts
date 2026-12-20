import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

test("all registry dependencies have integrity hashes and license metadata", () => {
  const { packages } = JSON.parse(readFileSync("package-lock.json", "utf8"));
  for (const name of Object.keys(packages)) {
    const entry = packages[name];
    if (!name.includes("node_modules/") || entry.link) continue;
    assert.match(entry.resolved, /^https:\/\/registry\.npmjs\.org\//, name);
    assert.match(entry.integrity, /^sha512-/, name);
    assert.ok(entry.license, name);
  }
});
