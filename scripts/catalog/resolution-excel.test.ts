import assert from "node:assert/strict";
import test from "node:test";
import { changes } from "../../packages/graph/src/changes/excel.ts";
import { listWorksheets } from "../../packages/graph/src/reads/excel.ts";
import { driveRootGet, reads, rootByName } from "../../packages/graph/src/reads/files.ts";
import { trustedChanges, trustedReads, verifyPrerequisites } from "./resolution.ts";
import { actionProof } from "./resolution-actions.ts";
import { verifyWorkbookChain, workbookTemplate } from "./resolution-workbook.ts";

const producers = trustedReads([...reads, driveRootGet, rootByName, listWorksheets]);
const entry = trustedChanges(changes, producers)[0]!;
const registry = new Map(producers.map(r => [r.id, r]));
const sheet = "/me/drive/items/{}/workbook/worksheets/{}";

test("the Excel post requires a file and workbook proof plus independently pinned sheet and single-cell lookups", () => {
  verifyPrerequisites([...producers, entry]);
  verifyWorkbookChain(entry, registry);
  verifyWorkbookChain(entry, registry, "fileEvidence");
  const proof = actionProof(entry);
  assert.equal(proof?.sourceId, "beta:api/workbookcomment-post-comments.md#POST /me/drive/items/{}/workbook/comments");
  assert.equal(proof?.effect, "post");
  const paths = [sheet, sheet + "/range(address='<address>')"];
  assert.deepEqual(proof?.checks.map(c => c.sourceId), ["v1.0:api/worksheet-get.md#GET " + sheet,
    "v1.0:api/range-get.md#GET " + paths[1]]);
  assert.deepEqual(entry.preflights.map(r => workbookTemplate(r, registry)), paths);
  const missing = new Map(registry);
  missing.delete(listWorksheets.operation.op);
  assert.throws(() => workbookTemplate(entry.preflights[0]!, missing), /missing workbook list producer/);
});

test("Excel cannot widen comment scope, addressing, content, session use or preflight access", () => {
  const p = JSON.parse(entry.preconditions);
  for (const override of [{ method: "PATCH" }, { version: "v1.0" as const }, { target: "users" },
    { scope: "Files.ReadWrite.All" }, { path: entry.path + "/replies" }, { preflights: [] }, { projection: "{}" }]) {
    assert.throws(() => actionProof({ ...entry, ...override }));
  }
  for (const drift of [{ consumes: {} }, { fields: ["mentions"] }, { fixed: { contentType: "rich" } },
    { status: 202 }, { body: {} }, { metadata: [] }, { session: true }]) {
    assert.throws(() => actionProof({ ...entry, preconditions: JSON.stringify({ ...p, ...drift }) }));
  }
  for (const projection of ["values", "formulas", "text"]) {
    const preflights = entry.preflights.map(read => ({ ...read, projection: JSON.stringify([projection]) }));
    assert.throws(() => actionProof({ ...entry, preflights, preconditions: JSON.stringify({ ...p, preflights }) }));
  }
});

test("named sheet creation is distinct from addressing a worksheet and checks a complete bounded list", () => {
  const add = trustedChanges(changes, producers)[1]!;
  assert.equal(workbookTemplate(add, registry), undefined);
  assert.equal(actionProof(add)?.effect, "create");
  const p = JSON.parse(add.preconditions);
  for (const drift of [{ fields: ["position"] }, { consumes: {} }, { fixed: {} }]) {
    assert.throws(() => actionProof({ ...add, preconditions: JSON.stringify({ ...p, ...drift }) }));
  }
  const preflights = add.preflights.map(r => ({ ...r, paging: "single" }));
  assert.throws(() => actionProof({ ...add, preflights, preconditions: JSON.stringify({ ...p, preflights }) }));
});

test("only the reviewed Excel writes can consume the separately authorized exact root chain", () => {
  for (const action of trustedChanges(changes, producers)) {
    for (const source of [driveRootGet, rootByName]) {
      const missing = new Map(registry);
      missing.delete(source.right.id);
      assert.throws(() => verifyWorkbookChain(action, missing), /missing workbook producer/);
    }
    verifyWorkbookChain(action, registry);
    for (const override of [{ target: "users" }, { method: "PATCH" }, { path: action.path + "/replies" },
      { operationId: "other" }, { authority: "other" }, { scope: "Files.ReadWrite.All" }]) {
      assert.throws(() => verifyWorkbookChain({ ...action, ...override }, registry), /unexpected exact-name consumer/);
    }
  }
});
