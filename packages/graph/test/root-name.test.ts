import assert from "node:assert/strict";
import test from "node:test";
import { defineRead } from "../src/contracts.ts";
import { exactRootName, rootName, rootNameSegment, rootNameSpec } from "../src/root-name.ts";

test("accepts one strict ASCII name and percent-encodes it for a single segment", () => {
  assert.equal(rootName.safeParse("Budget 2026.xlsx").success, true);
  assert.equal(rootNameSegment("Budget 2026.xlsx"), "Budget%202026.xlsx");
});

test("rejects separators, traversal, non-ASCII, control and edge characters", () => {
  for (const bad of ["../x", "a/b", "a\\b", "Café.txt", "bad\u0001", " lead", "trail.", ".hidden", "", "x".repeat(81) + ".txt",
    "con.txt", "NUL.docx", "file_vti_.xlsx", "a.b.docx", "abc.txt%2Fother", "x.docx?name", "File .txt", "sub/a.pptx"]) {
    assert.equal(rootName.safeParse(bad).success, false, JSON.stringify(bad));
    assert.equal(rootNameSegment(bad), undefined);
  }
});

test("exact match only, with no case or spacing aliases", () => {
  assert.equal(exactRootName({ name: "Budget.xlsx" }, "Budget.xlsx"), true);
  assert.equal(exactRootName({ name: "budget.xlsx" }, "Budget.xlsx"), false);
  assert.equal(exactRootName({ name: "Budget .xlsx" }, "Budget.xlsx"), false);
  assert.equal(exactRootName({ name: undefined }, "Budget.xlsx"), false);
});

test("only the pinned single-file root read can compose the path or issue its reference", () => {
  const op = { ...rootNameSpec(), source: "Files", terms: "file", label: { en: "Find", es: "Buscar", ja: "検索" },
    description: "Find file", example: { driveId: "b!drive", driveItemId: "root", name: "Notes.txt" } };
  const read = defineRead(op);
  assert.deepEqual(read.references?.parents, ["driveId"]);
  assert.deepEqual(read.right.requiresAny, [["files.drives.list"], ["files.drive.root.get"]]);
  for (const drift of [{ path: "/drives/{drive-id}/root:/{item-path}/children" }, { scope: "Files.Read.All" },
    { matchArgs: { "parentReference.driveId": "driveId" } }, { produces: { field: "id", kind: "files.driveRoot" } },
    { consumes: { driveId: op.consumes.driveId } }, { op: "files.any" }, { fileEvidence: undefined },
    { workbookEvidence: true as const }, { skipSelect: true as const }]) {
    assert.throws(() => defineRead({ ...op, ...drift }), /Invalid root name contract/);
  }
});
