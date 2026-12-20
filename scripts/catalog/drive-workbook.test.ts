import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import { assertSdkCall } from "./sdk-call.ts";
import { driveWorkbookProof, enrolledDriveWorkbooks, heldDriveWorkbooks } from "./resolution-drive-workbook.ts";
import { trustedReads, verifyPrerequisites } from "./resolution.ts";
import { verifyWorkbookChain } from "./resolution-workbook.ts";

test("a direct SDK selector requires its own include and the exact single awaited call", () => {
  const path = "includes/snippets/csharp/get-worksheets-csharp-snippets.md";
  const page = "[!INCLUDE [sample-code](../" + path + ")]";
  const line = 'var result = await graphClient.Drives["{drive-id}"].Items["{driveItem-id}"].Workbook.Worksheets.GetAsync();';
  assertSdkCall(page, path, line, line);
  assert.throws(() => assertSdkCall(page + "x", path, line, line));
  assert.throws(() => assertSdkCall(page, path, "using Microsoft.Graph.Drives;", line));
  assert.throws(() => assertSdkCall(page, path, line.replace('Drives["{drive-id}"]', "Me.Drive"), line));
  assert.throws(() => assertSdkCall(page, path, [line, line].join("\n"), line));
  assert.throws(() => assertSdkCall(page, path, line.replace("GetAsync", "PostAsync"), line));
});

test("reviewed drive workbook fields, selectors and authorities require complete enrollment and every producer", () => {
  const { reads } = heldDriveWorkbooks();
  const transports = trustedReads(reads);
  assert.equal(transports.length, 5);
  assert.equal(createHash("sha256").update(JSON.stringify(transports)).digest("hex"),
    "c959abfdecdb05434d3fb67f9fe1bc564100112dda028912090a7b3f51fb86ab");
  const live = trustedReads(evidenceReads);
  assert.equal(enrolledDriveWorkbooks([], transports), false);
  assert.equal(enrolledDriveWorkbooks(transports.toReversed(), transports), true);
  assert.throws(() => enrolledDriveWorkbooks(transports.slice(1), transports), /incomplete/);
  assert.throws(() => enrolledDriveWorkbooks(transports.map(t => ({ ...t, scope: "Files.Read" })), transports), /changed/);
  const all = enrolledDriveWorkbooks(live, transports) ? live : [...live, ...transports];
  verifyPrerequisites(all);
  const producers = new Map(all.map(t => [t.id, t]));
  const range = transports.find(t => t.id === "excel.drive.range");
  assert(range);
  verifyWorkbookChain(range, producers);
  producers.delete("files.drives.list");
  assert.throws(() => verifyWorkbookChain(range, producers), /missing workbook producer/);
  assert.throws(() => verifyPrerequisites(all.filter(t => t.id !== "excel.drive.worksheets")), /incompatible producer/);
  assert.throws(() => driveWorkbookProof(range, () => undefined, new Map()), /unproven/);
  assert.throws(() => driveWorkbookProof({ ...range, preconditions: range.preconditions.replace("false", "true") },
    () => undefined, new Map()), /changed drive workbook/);
});
