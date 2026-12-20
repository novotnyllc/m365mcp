import assert from "node:assert/strict";
import test from "node:test";
import { extraReads, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";
import { intentReport } from "./discovery-intent.mjs";

test("natural tasks retrieve the intended capability without crossing effect or grant boundaries", async () => {
  const report = await intentReport();
  for (const [locale, stats] of Object.entries(report)) {
    assert.equal(stats.total, 49);
    assert.deepEqual(stats.misses, [], locale);
    assert.deepEqual(stats.offMisses, [], locale);
    assert.deepEqual(stats.wrongEffect, [], locale);
    assert.deepEqual(stats.wrongAdvice, [], locale);
  }
});

test("unsupported, hidden, ambiguous and historical actions never suggest a neighboring change", async () => {
  const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
  const selected = rights.filter(right => right.id !== "tasks.todo.deleteTask");
  const grant = { rights: selected, eligible: selected.map(r => ({ ...r, status: "on" })), rev: "rev", recheck() {} };
  for (const task of ["Delete my calendar", "Borra mi calendario", "予定表を削除して",
    "Rename a OneDrive folder", "Renombra la carpeta de OneDrive", "OneDriveのフォルダ名を変更して", "Elimina una tarea de To Do",
    "Delete a To Do task", "To Doのタスクを削除して", "Create a Planner task", "Move a contact"]) {
    await assert.rejects(discovery.discover(grant, { task }, {}), { code: "unavailable" }, task);
  }
  for (const task of ["What did he send in the chat?", "Do not send mail", "¿Quién cambió mi tarea de Planner?",
    "チャネルに投稿したメッセージを確認したい", "Show the previous reply to the channel post"]) {
    const result = await discovery.discover(grant, { task }, {});
    assert.doesNotMatch(result, /intentId|reconnect|proposal/, task);
  }
  assert.match(await discovery.discover(grant, { task: "Complete the task" }, {}), /Clarify/);
});
