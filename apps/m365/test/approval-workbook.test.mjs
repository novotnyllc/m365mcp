import assert from "node:assert/strict";
import test from "node:test";
import { createRootWorkbook } from "@m365mcp/graph/src/changes/documents-xlsx.ts";
import { evidenceChanges, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { documentApproval, documentField } from "../src/approval-documents.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { rootFixture } from "./approval-documents-fixture.mjs";
import { release } from "../src/release-selection.ts";

test("workbook creation has independent localized review and no replacement authority", () => {
  const { operation } = createRootWorkbook;
  assert.ok(evidenceChanges.includes(createRootWorkbook));
  assert.equal(extraChanges.find(c => c.right.id === operation.op), createRootWorkbook);
  assert.ok(release.changes.some(c => c.change === createRootWorkbook));
  assert.throws(() => approvedChange({ ...createRootWorkbook }));
  const review = approvedChange(createRootWorkbook);
  assert.equal(review.scope, "shared");
  assert.deepEqual(review.submitLabel, operation.label);
  const cells = { label: "Data cells", value: 'Data!A1 = "7"\nData!B1 = 7' };
  for (const locale of ["en", "es", "ja"]) {
    const field = documentField(cells, locale);
    assert.notEqual(field.label, cells.label);
    assert.equal(field.value, cells.value);
  }
  for (const op of ["files.xlsx.create", "files.xlsx.replace", "files.xlsx.replaceInRoot"]) {
    assert.throws(() => documentApproval({ ...createRootWorkbook, operation: { ...operation, op } }));
  }
});

for (const outcome of ["Completed", "Rejected", "Unknown"]) {
  test("new workbook reviews literal cells and preserves one " + outcome + " receipt", async t => {
    const { account, request, f, calls, preview, restart } = await rootFixture(t, createRootWorkbook);
    const send = f.graph;
    f.graph = wire => {
      if (wire.method === "PUT" && outcome === "Rejected") return new Response(null, { status: 409 });
      if (wire.url.includes("contentStream") && outcome === "Unknown") throw Error("lost verification");
      return send(wire);
    };
    for (const patch of [{ rows: [["=A1"]] }, { overwrite: true }, { name: "file.xlsm" }]) {
      await assert.rejects(account.propose({ ...request, args: { ...request.args, ...patch } }));
    }
    const proposal = await account.propose(request);
    for (const [lang, warning] of [["en", /No formulas.*replace/], ["es", /sin fórmulas.*reemplazar/], ["ja", /数式.*置き換わる/]]) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      assert.match(html, warning);
      assert.match(html, /Proposal\.xlsx.*Data!A1 = &quot;7&quot;.*Data!B1 = 7.*Data!A2 = &quot;&lt;Title&gt;&quot;.*Data!B2 = -4.*SHA-256/s);
      assert.doesNotMatch(html, /b!drive|root-opaque|ref_|<Title>/);
      assert(calls.every(r => r.method === "GET"));
      if (lang === "ja") await f.consent(page);
    }
    restart();
    assert.equal((await account.propose(request, proposal.intentId)).status, outcome);
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].method, "PUT");
    assert.equal(new URL(writes[0].url).searchParams.get("@microsoft.graph.conflictBehavior"), "fail");
  });
}
