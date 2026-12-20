import assert from "node:assert/strict";
import test from "node:test";
import { evidenceReads } from "@m365mcp/graph/src/registry.ts";
import { driveRootGet, listDrives, textDownload } from "@m365mcp/graph/src/reads/files.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";
import { release } from "../../apps/m365/src/release-selection.ts";
import { baseline, measureDiscovery } from "./discovery-quality.mjs";

test("redirect downloads stay excluded and a business root needs its own drive producer", () => {
  assert.ok(evidenceReads.includes(textDownload) && evidenceReads.includes(driveRootGet));
  assert.ok(!release.rights.some(right => right.id === textDownload.right.id));
  assert.throws(() => compileSelection({ reads: [textDownload], changes: [] }), /Unreviewed registration/);
  assert.ok(release.reads.includes(driveRootGet));
  assert.ok(!release.programReads.includes(driveRootGet));
  assert.throws(() => compileSelection({ reads: [driveRootGet], changes: [] }), /unreachable/);
  assert.deepEqual(compileSelection({ reads: [listDrives, driveRootGet], changes: [] }).reads, [listDrives, driveRootGet]);
  assert.throws(() => compileSelection({ reads: evidenceReads, changes: [] }), /Unreviewed registration/);
});

test("offline multilingual retrieval, access boundaries and scaled wire budgets", async () => {
  const report = await measureDiscovery();
  assert.equal(report.retrieval.length, 12);
  for (const { grant, locale, state, tasks, labels } of report.retrieval) {
    assert.equal(tasks.total, baseline[grant].total);
    assert.ok(tasks.hits >= baseline[grant][locale], JSON.stringify({ grant, locale, state, tasks }));
    assert.equal(labels.first, labels.total);
    assert.equal(labels.total, grant === "mail" ? 13 : report.compiled.operations);
    assert.ok(tasks.hits / tasks.total >= 0.9, JSON.stringify({ grant, locale, state, tasks }));
  }
  assert.equal(report.passed, true);
  assert.ok(report.compiled.operations >= 62);
  assert.equal(report.synthetic.operations, 308);
  assert.ok(report.registry.operations > report.compiled.operations);
  for (const result of Object.values(report.registry.labels)) assert.equal(result.first, report.registry.operations);
  for (const size of [report.compiled, report.synthetic, report.registry]) {
    assert.ok(size.browse.pages > size.topics);
    assert.equal(size.detail.pages, size.operations);
    assert.ok(size.descriptors.bytes < 5000 && size.browse.peakBytes <= 4096 && size.detail.peakBytes <= 12288);
  }
});
