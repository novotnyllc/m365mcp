import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { reads } from "../../src/reads/mail.ts";
import { MailReader, type GraphGrant, type CursorStore } from "../../src/transport.ts";

const rule = { id: "AQAAAJ5dZp8=", displayName: "Review", sequence: 1, isEnabled: true };
const category = { id: "4a9c8bee-4771-4a30-aafe-ea4221cab9e9", displayName: "Travel", color: "preset6" };
const attachment = { id: "A=", name: "notes.pdf", contentType: "application/pdf", size: 142, isInline: false };
const note = { id: "N=", subject: "Project", lastModifiedDateTime: "2026-01-01T00:00:00Z" };
const folderId = "F=";
const messageId = "M=";
const settings = "MailboxSettings.Read";
const notes = "ShortNotes.Read";
type Example = [op: string, scope: string, path: string, args: Record<string, unknown>, row: Record<string, unknown>, page?: boolean | "provider"];
const cases: Example[] = [
  ["mail.notes.list", notes, "v1.0/me/notes", {}, note, true],
  ["mail.notes.get", notes, "v1.0/me/notes/N%3D", { noteId: note.id }, {
    id: note.id, subject: note.subject, createdDateTime: null, lastModifiedDateTime: note.lastModifiedDateTime,
    categories: ["Travel"], hasAttachments: true,
  }],
  ["mail.notes.attachments", notes, "v1.0/me/notes/N%3D/attachments", { noteId: note.id }, attachment, "provider"],
  ["mail.categories.list", settings, "v1.0/me/outlook/masterCategories", {}, category, true],
  ["mail.categories.get", settings, "v1.0/me/outlook/masterCategories/" + category.id, { categoryId: category.id }, category],
  ["mail.rules.list", settings, "v1.0/me/mailFolders/inbox/messageRules", {}, rule, true],
  ["mail.rules.get", settings, "v1.0/me/mailFolders/inbox/messageRules/AQAAAJ5dZp8%3D", { ruleId: rule.id },
    { ...rule, hasError: false, isReadOnly: false }],
  ["mail.attachments.list", "Mail.Read", "v1.0/me/messages/M%3D/attachments", { messageId }, attachment, true],
  ["mail.attachments.inFolder", "Mail.Read", "v1.0/me/mailFolders/F%3D/messages/M%3D/attachments", { folderId, messageId }, attachment, true],
  ["mail.folders.get", "Mail.ReadBasic", "beta/me/mailFolders/F%3D", { folderId }, {
    id: folderId, displayName: "Inbox", wellKnownName: "inbox", isHidden: false, childFolderCount: 2, totalItemCount: 12, unreadItemCount: 3,
  }],
  ["mail.folders.operations", "Mail.Read", "beta/me/mailFolders/F%3D/operations", { folderId },
    { id: "4a9c8bee-4771-4a30-aafe-ea4221cab9e9", status: "running" }, "provider"],
  ["mail.folders.message", "Mail.ReadBasic", "v1.0/me/mailFolders/F%3D/messages/M%3D", { folderId, messageId },
    { id: messageId, subject: null, categories: ["Travel"], isRead: false, isDraft: false }],
  ["mail.messages.status", "Mail.Read", "beta/me/messages/M%3D", { messageId },
    { id: messageId, isRead: false, isDraft: false, hasAttachments: true, unsubscribeEnabled: true }],
  ["mail.focused.overrides", "Mail.Read", "v1.0/me/inferenceClassification/overrides", {},
    { id: "overrideId", classifyAs: "focused", senderEmailAddress: { address: "pat@example.test" } }, true],
  ["mail.settings.locale", settings, "v1.0/me/mailboxSettings", {},
    { language: { locale: "es-ES" }, timeZone: "UTC", dateFormat: "d/M/yyyy", timeFormat: "HH:mm" }],
  ["mail.settings.hours", settings, "v1.0/me/mailboxSettings/workingHours", {}, {
    daysOfWeek: ["monday", "friday"], startTime: "08:00:00", endTime: "17:00:00", timeZone: { name: "UTC" },
  }],
  ["mail.settings.replies", settings, "v1.0/me/mailboxSettings/automaticRepliesSetting", {}, {
    status: "scheduled", scheduledStartDateTime: { dateTime: "2026-01-01T00:00:00", timeZone: "UTC" },
    scheduledEndDateTime: { dateTime: "2026-01-03T00:00:00", timeZone: "UTC" },
  }],
  ["mail.folders.targets", "Mail.ReadBasic", "beta/me/mailFolders", {},
    { id: folderId, displayName: "Inbox", wellKnownName: "inbox" }, true],
  ["mail.folders.childTargets", "Mail.ReadBasic", "beta/me/mailFolders/F%3D/childFolders", { folderId },
    { id: "C=", displayName: "Travel", wellKnownName: null }, true],
  ["mail.messages.targets", "Mail.ReadBasic", "beta/me/messages", {},
    { id: messageId, subject: "Travel", categories: ["Travel"], flag: { flagStatus: "flagged" } }, true],
];

test("each candidate covers an independent read and has a closed discovery example", () => {
  assert.deepEqual(reads.map(r => r.operation.op).sort(), cases.map(([op]) => op).sort());
  for (const { right, operation, plan } of reads) {
    assert.equal(right.id, operation.op);
    assert.equal(right.effect, "read");
    assert.equal(operation.args.additionalProperties, false);
    assert.equal(plan(operation.example).method, "GET");
    assert.deepEqual(Object.keys(operation.label), ["en", "es", "ja"]);
  }
});

for (const [op, scope, path, args, expected, page] of cases) {
  test(op + " checks the exact grant, URL, projection and target", async t => {
    const entry = reads.find(r => r.operation.op === op);
    assert.ok(entry);
    assert.deepEqual(entry.right.scopes, [scope]);
    const db = new DatabaseSync(":memory:");
    t.after(() => db.close());
    const references: CursorStore = {
      async put(_, record, _expires, check) {
        check();
        assert.doesNotMatch(record, /PRIVATE|Travel|Inbox/);
        return crypto.randomUUID();
      },
      async get() { assert.fail("unexpected lookup"); },
    };
    const reader = new MailReader(() => references, {
      exec(query, ...params) { return db.prepare(query).all(...params); },
    }, reads);
    const calls: Request[] = [];
    const grant: GraphGrant = {
      identity: { tid: "tenant", oid: "subject" }, clientId: "example", lineage: "L",
      generation: 1, revision: 1, rev: "current", policyVersion: "v1", rights: [entry.right], recheck() {},
      async dispatch(id, prepare) {
        assert.equal(id, op);
        return prepare("synthetic")();
      },
    };
    const row = {
      ...expected, parentFolderId: folderId, "@odata.type": "PRIVATE", webLink: "https://example.test/private",
      body: { content: "PRIVATE" }, bodyPreview: "PRIVATE", contentBytes: "PRIVATE", actions: { forwardTo: ["PRIVATE"] },
      conditions: { fromAddresses: ["PRIVATE"] }, unsubscribeData: ["PRIVATE"], internetMessageHeaders: ["PRIVATE"],
      attachments: ["PRIVATE"], automaticRepliesSetting: { externalReplyMessage: "PRIVATE" },
      language: { locale: "es-ES", displayName: "PRIVATE" }, resourceLocation: "https://example.test/private",
      externalReplyMessage: "<html>PRIVATE</html>", internalReplyMessage: "PRIVATE", externalAudience: "PRIVATE",
      ...(op === "mail.settings.hours" && { timeZone: { name: "UTC", standardOffset: "PRIVATE" } }),
      senderEmailAddress: { address: "pat@example.test", name: "PRIVATE" },
    };
    t.mock.method(globalThis, "fetch", async (req: Request) => {
      calls.push(req);
      return Response.json(page ? { value: [row] } : row);
    });
    const input = page === true ? { ...args, limit: 3 } : args;
    const sibling = reads.filter(r => r.operation.op !== op).map(r => r.right);
    await assert.rejects(reader.read({ ...grant, rights: sibling }, op, input), { code: "unavailable" });
    await assert.rejects(reader.read({ ...grant, rights: [{ ...entry.right, scopes: ["Notes.Read"] }] }, op, input),
      { code: "unavailable" });
    for (const extra of [{ account: "other" }, { version: "beta" }, { $select: "body" }, { limit: 11 }]) {
      await assert.rejects(reader.read(grant, op, { ...input, ...extra }), { code: "invalid_arguments" });
    }
    for (const key of Object.keys(args)) {
      await assert.rejects(reader.read(grant, op, { ...input, [key]: "a%2Fb" }), { code: "invalid_arguments" });
    }
    assert.equal(calls.length, 0);
    const result = await reader.read(grant, op, input);
    const protectedId = ["mail.categories.get", "mail.notes.get", "mail.folders.targets",
      "mail.folders.childTargets", "mail.messages.targets"].includes(op);
    const issued = result.items[0]?.id;
    if (protectedId) assert.match(String(issued), /^ref_[\w-]+\.[\w-]+$/);
    assert.deepEqual(result, { items: [protectedId ? { ...expected, id: issued } : expected], complete: true });
    assert.equal(calls.length, 1);
    const request = calls[0];
    assert.ok(request);
    assert.equal(request.method, "GET");
    assert.equal(request.body, null);
    assert.equal(request.redirect, "manual");
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path);
    const selected = Object.keys(expected);
    if (op === "mail.folders.message" || op === "mail.folders.childTargets") {
      selected.push("parentFolderId");
      assert.throws(() => entry.plan(args).project({ ...row, parentFolderId: "OTHER" }), { code: "provider_error" });
    }
    if (page === "provider") assert.throws(() => entry.plan({ ...args, limit: 1 }), { code: "invalid_arguments" });
    const queryless = ["mail.folders.operations", "mail.settings.hours", "mail.settings.replies"].includes(op);
    assert.deepEqual(Object.fromEntries(url.searchParams), queryless ? {} : {
      $select: selected.join(","), ...(page === true && { $top: "3" }),
    });
    if (!page && expected.id) {
      assert.throws(() => entry.plan(args).project({ ...row, id: "OTHER" }), { code: "provider_error" });
    }
  });
}
