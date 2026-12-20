import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges } from "@m365mcp/graph/src/registry.ts";
import { releasePins } from "../src/release-pins.ts";
import { candidateFor, snapshot } from "../src/release-snapshot.ts";
import { release } from "../src/release-selection.ts";

// Keep the expected choices independent of the registry and its generated permission list.
const calendar = ["appointment", "invite", "rescheduleAppointment", "rescheduleMeeting", "deleteAppointment",
  "accept", "tentativelyAccept", "decline", "cancel"];
const reviewed = {
  calendar: [...calendar, "dismissReminder", "snoozeReminder"], "calendar.named": calendar,
  excel: ["comments.create", "worksheets.add"],
  files: ["xlsx.createInRoot", "text.createInRoot", "docx.createInRoot", "pptx.createInRoot",
    "text.replaceInRoot", "docx.replaceInRoot", "pptx.replaceInRoot"],
  mail: ["copy", "folders.categorize", "folders.flag", "rules.createCategory", "folders.create", "folders.createChild", "folders.rename", "categories.create", "categories.recolor",
    "notes.rename", "messages.organize", "rules.disable", "recall", "unsubscribe", "createReplyAll", "createForward"],
  onenote: ["createPage", "appendPage", "createNotebook", "createSection", "createSectionGroup"],
  "people.contacts": ["createFolder", "create", "createChildFolder", "createInFolder", "renameFolder", "update", "delete"],
  "sharepoint.items": ["rename", "create"],
  "tasks.todo": ["createList", "renameList", "createTask", "renameTask", "completeTask", "deleteTask",
    "addStep", "renameStep", "checkStep", "deleteStep"],
  "tasks.planner": ["moveBucket", "moveInBucket", "moveInProgress", "moveUnassigned", "checkStep", "renamePlan", "createTask", "createBucket", "renameBucket", "addStep", "renameTask",
    "completeTask", "deleteTask", "postComment"],
  teams: ["markUnreadAfter", "postChat", "postChannel", "replyChannel", "quoteChat", "mentionChat", "mentionChannel", "mentionReply",
    "reactChat", "reactPost", "reactReply", "unreactChat", "unreactPost", "unreactReply",
    "forwardChat", "forwardPost", "forwardReply", "hideChat", "unhideChat"],
};
const calendarSends = ["invite", "rescheduleMeeting", "accept", "tentativelyAccept", "decline", "cancel"];
const sends = new Set(["mail.unsubscribe", ...calendarSends.flatMap(key => ["calendar." + key, "calendar.named." + key])]);

test("only individually reviewed additional actions enter release consent and confirmation", () => {
  const expected = Object.entries(reviewed).flatMap(([group, actions]) => actions.map(key => group + "." + key)).sort();
  assert.deepEqual(extraChanges.map(change => change.operation.op).sort(), expected);
  assert.deepEqual(release.changes.map(({ change }) => change.right.id).sort(), expected);
  for (const { change, submitLabel, translations } of release.changes) {
    const op = change.operation.op;
    const right = release.rights.find(r => r.id === op);
    assert.equal(right.effect, sends.has(op) ? "send" : "write", op);
    assert.equal(right.effect, change.operation.effect, op);
    assert.equal(right.id, change.transport.authority, op);
    for (const lang of ["en", "es", "ja"]) {
      const guidance = lang === "en" ? change.guidance : translations[lang];
      assert.equal(right.individualChoice.impact[lang], guidance.consequence, op);
      assert.ok(submitLabel[lang].trim() && guidance.reconcile.trim(), op);
    }
  }
});

test("the thirteen scoped actions require independent fresh choices and roll back without a scope change", () => {
  const ids = new Set([
    "mail.copy", "mail.folders.categorize", "mail.folders.flag", "mail.rules.createCategory",
    "calendar.dismissReminder", "calendar.snoozeReminder", "teams.markUnreadAfter", "files.xlsx.createInRoot",
    "tasks.planner.moveBucket", "tasks.planner.moveInBucket", "tasks.planner.moveInProgress",
    "tasks.planner.moveUnassigned", "tasks.planner.checkStep",
  ]);
  const candidate = candidateFor(releasePins);
  const previous = snapshot({ ...candidate, changes: candidate.changes.filter(id => !ids.has(id)) });
  const { authority, changes, ...unchanged } = releasePins;
  assert.notEqual(previous.pins.authority, authority);
  assert.deepEqual(previous.pins, {
    ...unchanged, changes: changes.filter(([id]) => !ids.has(id)), authority: previous.pins.authority,
  });
  assert.deepEqual(release.delegatedScopes, previous.registration.delegatedScopes);
  const { rights } = release;
  for (const id of ids) {
    const right = rights.find(r => r.id === id);
    assert.equal(release.canPropose({ rights }, id), true, id);
    assert.equal(previous.registration.canPropose({ rights }, id), false, id);
    assert.equal(release.canPropose({ rights: previous.registration.rights }, id), false, id);
    for (const patch of [{ revision: "stale" }, { limits: "stale" }, { scopes: [] }, { effect: "read" }]) {
      assert.equal(release.canPropose({ rights: rights.map(r => r === right ? { ...right, ...patch } : r) }, id), false, id);
    }
    const prerequisites = [...(right.requiresAny ?? []), ...(right.requiresRights ?? []).map(required => [required])];
    for (const group of [[id], ...prerequisites]) {
      assert.equal(release.canPropose({ rights: rights.filter(r => !group.includes(r.id)) }, id), false, id);
    }
  }
});
