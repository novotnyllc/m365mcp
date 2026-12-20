import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { folderAttachmentDetail, reads as registered } from "../../src/reads/mail.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, type GraphGrant, type CursorStore } from "../../src/transport.ts";

const reads = [...registered, folderAttachmentDetail];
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
  ["mail.attachments.get", "Mail.Read", "v1.0/me/messages/M%3D/attachments/A%3D", { messageId, attachmentId: attachment.id },
    { ...attachment, lastModifiedDateTime: note.lastModifiedDateTime }],
  ["mail.attachments.inFolder", "Mail.Read", "v1.0/me/mailFolders/F%3D/messages/M%3D/attachments", { folderId, messageId }, attachment, true],
  ["mail.attachments.folderDetail", "Mail.Read", "v1.0/me/mailFolders/F%3D/messages/M%3D/attachments/A%3D",
    { folderId, messageId, attachmentId: attachment.id }, { ...attachment, lastModifiedDateTime: note.lastModifiedDateTime }],
  ["mail.folders.get", "Mail.ReadBasic", "beta/me/mailFolders/F%3D", { folderId }, {
    id: folderId, displayName: "Inbox", wellKnownName: "inbox", isHidden: false, childFolderCount: 2, totalItemCount: 12, unreadItemCount: 3,
  }],
  ["mail.folders.operations", "Mail.Read", "beta/me/mailFolders/F%3D/operations", { folderId },
    { id: "4a9c8bee-4771-4a30-aafe-ea4221cab9e9", status: "running" }, "provider"],
  ["mail.folders.operation", "Mail.Read", "beta/me/mailFolders/F%3D/operations/" + category.id,
    { folderId, operationId: category.id }, { id: category.id, status: "succeeded" }],
  ["mail.folders.messages", "Mail.ReadBasic", "beta/me/mailFolders/F%3D/messages", { folderId },
    { id: messageId, subject: null, isRead: false, isDraft: false }, true],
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
  for (const { right, operation, plan, references } of reads) {
    assert.equal(right.id, operation.op);
    assert.equal(right.effect, "read");
    assert.equal(operation.args.additionalProperties, false);
    if (references?.consumes) {
      assert.deepEqual(references.parse(operation.example), operation.example);
      assert.deepEqual(Object.keys(references.consumes).sort(), Object.keys(issuers[right.id] ?? {}).sort());
    } else assert.equal(plan(operation.example).method, "GET");
    assert.deepEqual(Object.keys(operation.label), ["en", "es", "ja"]);
  }
});

const located = { folderId: "mail.folders.get", messageId: "mail.folders.messages" };
const issuers: Record<string, Record<string, string>> = {
  "mail.notes.get": { noteId: "mail.notes.list" },
  "mail.notes.attachments": { noteId: "mail.notes.list" },
  "mail.categories.get": { categoryId: "mail.categories.list" },
  "mail.rules.get": { ruleId: "mail.rules.list" },
  "mail.attachments.list": { messageId: "mail.messages.targets" },
  "mail.attachments.get": { messageId: "mail.messages.targets", attachmentId: "mail.attachments.list" },
  "mail.attachments.inFolder": located,
  "mail.attachments.folderDetail": { ...located, attachmentId: "mail.attachments.inFolder" },
  "mail.folders.get": { folderId: "mail.folders.targets" },
  "mail.folders.operations": { folderId: "mail.folders.targets" },
  "mail.folders.operation": { folderId: "mail.folders.get", operationId: "mail.folders.operations" },
  "mail.folders.messages": { folderId: "mail.folders.get" },
  "mail.folders.message": located,
  "mail.messages.status": { messageId: "mail.messages.targets" },
  "mail.folders.childTargets": { folderId: "mail.folders.targets" },
};

function responseRow(op: string, expected: Record<string, unknown>) {
  return {
    ...expected, parentFolderId: folderId, "@odata.type": "PRIVATE", webLink: "https://example.test/private",
    body: { content: "PRIVATE" }, bodyPreview: "PRIVATE", contentBytes: "PRIVATE", actions: { forwardTo: ["PRIVATE"] },
    conditions: { fromAddresses: ["PRIVATE"] }, unsubscribeData: ["PRIVATE"], internetMessageHeaders: ["PRIVATE"],
    attachments: ["PRIVATE"], automaticRepliesSetting: { externalReplyMessage: "PRIVATE" },
    language: { locale: "es-ES", displayName: "PRIVATE" }, resourceLocation: "https://example.test/private",
    externalReplyMessage: "<html>PRIVATE</html>", internalReplyMessage: "PRIVATE", externalAudience: "PRIVATE",
    ...(op === "mail.settings.hours" && { timeZone: { name: "UTC", standardOffset: "PRIVATE" } }),
    senderEmailAddress: { address: "pat@example.test", name: "PRIVATE" },
  };
}

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const references: CursorStore = {
    async put(_, record, _expires, check) {
      check();
      assert.doesNotMatch(record, /PRIVATE|Travel|Inbox/);
      const key = crypto.randomUUID();
      store.set(key, record);
      return key;
    },
    async get(_, key) { return store.get(key); },
  };
  const reader = new MailReader(() => references, {
    exec(query, ...params) { return db.prepare(query).all(...params); },
  }, reads);
  const calls: Request[] = [];
  const authorities: string[] = [];
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "example", lineage: "L",
    generation: 1, revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(r => r.right), recheck() {},
    async dispatch(id, prepare) {
      authorities.push(id);
      return prepare("synthetic")();
    },
  };
  const overrides: object[] = [];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    const override = overrides.shift();
    if (override) return Response.json(override);
    const path = new URL(req.url).pathname;
    const item = cases.find(c => "/" + c[2] === path);
    assert.ok(item, path);
    const [op, , , , expected, page] = item;
    const row = responseRow(op, expected);
    return Response.json(page ? { value: [row] } : row);
  });
  const refs = new Map<string, unknown>();
  async function argumentsFor(op: string) {
    const input: Record<string, unknown> = {};
    for (const [key, issuer] of Object.entries(issuers[op] ?? {})) {
      if (!refs.has(issuer)) {
        const page = await reader.read(grant, issuer, await argumentsFor(issuer));
        refs.set(issuer, page.items[0]?.id);
      }
      input[key] = refs.get(issuer);
    }
    return input;
  }
  return { grant, calls, authorities, reader, argumentsFor, overrides, store, refs };
}

for (const [op, scope, path, args, expected, page] of cases) {
  test(op + " checks the exact grant, URL, projection and target", async t => {
    const entry = reads.find(r => r.operation.op === op);
    assert.ok(entry);
    assert.deepEqual(entry.right.scopes, [scope]);
    const { reader, grant, calls, authorities, argumentsFor, refs } = fixture(t);
    const input = { ...await argumentsFor(op), ...(page === true && { limit: 3 }) };
    const row = responseRow(op, expected);
    calls.length = authorities.length = 0;
    const sibling = reads.filter(r => r.operation.op !== op).map(r => r.right);
    await assert.rejects(reader.read({ ...grant, rights: sibling }, op, input), { code: "unavailable" });
    await assert.rejects(reader.read({ ...grant, rights: [{ ...entry.right, scopes: ["Notes.Read"] }] }, op, input),
      { code: "unavailable" });
    for (const extra of [{ account: "other" }, { version: "beta" }, { $select: "body" }, { limit: 11 }]) {
      await assert.rejects(reader.read(grant, op, { ...input, ...extra }), { code: "invalid_arguments" });
    }
    for (const key of Object.keys(args)) {
      for (const raw of [args[key], "a%2Fb"]) {
        await assert.rejects(reader.read(grant, op, { ...input, [key]: raw }), { code: "invalid_arguments" });
      }
    }
    if (refs.size) {
      const identity = { ...grant.identity, oid: "other" };
      for (const change of [{ identity }, { lineage: "other" }, { generation: 2 }]) {
        await assert.rejects(reader.read({ ...grant, ...change }, op, input), { code: "invalid_arguments" });
      }
    }
    for (const issuer of refs.keys()) {
      const rights = grant.rights.filter(r => r.id !== issuer);
      await assert.rejects(reader.read({ ...grant, rights }, op, input), { code: "unavailable" });
      const stale = grant.rights.map(r => r.id === issuer ? { ...r, revision: "stale" } : r);
      await assert.rejects(reader.read({ ...grant, rights: stale }, op, input), { code: "unavailable" });
    }
    assert.equal(calls.length, 0);
    const result = await reader.read(grant, op, input);
    const protectedId = "id" in expected;
    const issued = result.items[0]?.id;
    if (protectedId) assert.match(String(issued), /^ref_[\w-]+\.[\w-]+$/);
    assert.deepEqual(result, { items: [protectedId ? { ...expected, id: issued } : expected], complete: true });
    const guarded = op === "mail.attachments.inFolder" || op === "mail.attachments.folderDetail";
    assert.deepEqual(authorities, guarded ? [op, op, op] : [op]);
    if (guarded) {
      const probe = "https://graph.microsoft.com/v1.0/me/mailFolders/F%3D/messages/M%3D?%24select=id%2CparentFolderId";
      assert.equal(calls[0]?.url, probe);
      assert.equal(calls[2]?.url, probe);
    }
    const request = calls[guarded ? 1 : 0];
    assert.ok(request);
    assert.equal(request.method, "GET");
    assert.equal(request.body, null);
    assert.equal(request.redirect, "manual");
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path);
    const selected = Object.keys(expected);
    if (op === "mail.folders.messages" || op === "mail.folders.message" || op === "mail.folders.childTargets") {
      selected.push("parentFolderId");
      assert.throws(() => entry.plan(args).project({ ...row, parentFolderId: "OTHER" }), { code: "provider_error" });
    }
    if (page === "provider") assert.throws(() => entry.plan({ ...args, limit: 1 }), { code: "invalid_arguments" });
    const queryless = ["mail.folders.operations", "mail.folders.operation", "mail.settings.hours", "mail.settings.replies"].includes(op);
    assert.deepEqual(Object.fromEntries(url.searchParams), queryless ? {} : {
      $select: selected.join(","), ...(page === true && { $top: "3" }),
    });
    if (!page && expected.id) {
      assert.throws(() => entry.plan(args).project({ ...row, id: "OTHER" }), { code: "provider_error" });
    }
  });
}

test("folder references require matching issuers and a verified message location on both sides of the page", async t => {
  const { reader, grant, argumentsFor, calls, overrides, store, refs } = fixture(t);
  const op = "mail.attachments.inFolder";
  const input = await argumentsFor(op);
  const other = { id: "B=", displayName: "Inbox", wellKnownName: null };
  overrides.push({ value: [other] }, { ...other, isHidden: false, childFolderCount: 0, totalItemCount: 0, unreadItemCount: 0 });
  const sibling = (await reader.read(grant, "mail.folders.targets", {})).items[0]?.id;
  const elsewhere = (await reader.read(grant, "mail.folders.get", { folderId: sibling })).items[0]?.id;
  const global = (await reader.read(grant, "mail.messages.targets", {})).items[0]?.id;
  const operation = await argumentsFor("mail.folders.operation");
  calls.length = 0;
  await assert.rejects(reader.read(grant, "mail.folders.operation", { ...operation, folderId: elsewhere }),
    { code: "invalid_arguments" });
  for (const consumer of [op, "mail.folders.message"]) {
    for (const wrong of [{ folderId: elsewhere }, { folderId: refs.get("mail.folders.targets") }, { messageId: global }]) {
      await assert.rejects(reader.read(grant, consumer, { ...input, ...wrong }), { code: "invalid_arguments" });
    }
  }
  assert.equal(calls.length, 0);
  const saved = store.size;
  const current = { id: messageId, parentFolderId: folderId };
  const moved = { ...current, parentFolderId: other.id };
  overrides.push(moved);
  await assert.rejects(reader.read(grant, op, input), { code: "provider_error" });
  assert.equal(calls.length, 1);
  overrides.push(current, { value: [attachment] }, moved);
  await assert.rejects(reader.read(grant, op, input), { code: "provider_error" });
  assert.equal(calls.length, 4);
  assert.equal(store.size, saved);
});

test("nested folders retain the complete issuer chain after folder detail lookup", async t => {
  const { reader, grant, argumentsFor, calls, overrides, store } = fixture(t);
  const children = "mail.folders.childTargets";
  const first = await reader.read(grant, children, await argumentsFor(children));
  const parent = { folderId: first.items[0]?.id };
  const nested = { id: "D=", displayName: "Travel", wellKnownName: null };
  const saved = store.size;
  overrides.push({ value: [{ ...nested, parentFolderId: folderId }] });
  await assert.rejects(reader.read(grant, children, parent), { code: "provider_error" });
  assert.equal(store.size, saved);
  overrides.push({ value: [{ ...nested, parentFolderId: "C=" }] });
  const child = { folderId: (await reader.read(grant, children, parent)).items[0]?.id };
  overrides.push({ value: [{ id: "O=", status: "running" }] },
    { ...nested, isHidden: false, childFolderCount: 0, totalItemCount: 1, unreadItemCount: 0 });
  const operations = await reader.read(grant, "mail.folders.operations", child);
  assert.match(String(operations.items[0]?.id), /^ref_/);
  const detail = await reader.read(grant, "mail.folders.get", child);
  const input = { folderId: detail.items[0]?.id };
  const messages = "mail.folders.messages";
  calls.length = 0;
  for (const issuer of ["mail.folders.targets", children, "mail.folders.get"]) {
    const rights = grant.rights.filter(r => r.id !== issuer);
    await assert.rejects(reader.read({ ...grant, rights }, messages, input), { code: "unavailable" });
  }
  assert.equal(calls.length, 0);
  overrides.push({ value: [{ id: messageId, subject: null, isRead: true, isDraft: false, parentFolderId: nested.id }] });
  const result = await reader.read(grant, messages, input);
  assert.equal(new URL(calls[0]?.url ?? "").pathname, "/beta/me/mailFolders/D%3D/messages");
  assert.match(String(result.items[0]?.id), /^ref_/);
  assert.doesNotMatch(JSON.stringify(result), /D=|M=|parentFolderId/);
});

test("an attachment lookup cannot switch messages or substitute another attachment list", async t => {
  const { reader, grant, argumentsFor, overrides, calls } = fixture(t);
  const op = "mail.attachments.get";
  const input = await argumentsFor(op);
  overrides.push({ value: [{ id: "other", subject: "Different", categories: [], flag: null }] });
  const other = (await reader.read(grant, "mail.messages.targets", {})).items[0]?.id;
  const noteArgs = await argumentsFor("mail.notes.attachments");
  const noteFile = (await reader.read(grant, "mail.notes.attachments", noteArgs)).items[0]?.id;
  const folderArgs = await argumentsFor("mail.attachments.inFolder");
  const folderFile = (await reader.read(grant, "mail.attachments.inFolder", folderArgs)).items[0]?.id;
  calls.length = 0;
  for (const wrong of [{ messageId: other }, { attachmentId: noteFile }, { attachmentId: folderFile }]) {
    await assert.rejects(reader.read(grant, op, { ...input, ...wrong }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
});

test("every selected folder attachment page checks the same parent before and after reading", async t => {
  const { reader, grant, argumentsFor, overrides, calls, store } = fixture(t);
  const op = "mail.attachments.inFolder";
  const args = await argumentsFor(op);
  const selected = reads.find(read => read.right.id === op);
  assert.ok(selected && extraReads.includes(selected));
  const url = selected.plan({ folderId, messageId }).url.href;
  const probe = "https://graph.microsoft.com/v1.0/me/mailFolders/F%3D/messages/M%3D?%24select=id%2CparentFolderId";
  const next = url + "&$skip=1";
  const verified = { id: messageId, parentFolderId: folderId };
  const moved = { ...verified, parentFolderId: "Elsewhere=" };
  calls.length = 0;
  overrides.push(verified, { value: [attachment], "@odata.nextLink": next }, verified);
  const page = await reader.read(grant, op, args);
  assert.ok(page.cursor);
  assert.deepEqual(calls.map(c => c.url), [probe, url, probe]);
  const count = store.size;
  calls.length = 0;
  overrides.push(moved);
  await assert.rejects(reader.read(grant, op, args, page.cursor), { code: "provider_error" });
  assert.deepEqual(calls.map(c => c.url), [probe]);
  calls.length = 0;
  overrides.push(verified, { value: [{ ...attachment, id: "Second=" }] }, moved);
  await assert.rejects(reader.read(grant, op, args, page.cursor), { code: "provider_error" });
  assert.deepEqual(calls.map(c => c.url), [probe, next, probe]);
  assert.equal(store.size, count);
});

test("attachment detail verifies the list issuer, message and location again before disclosing metadata", async t => {
  assert.ok(evidenceReads.includes(folderAttachmentDetail) && extraReads.includes(folderAttachmentDetail));
  const { reader, grant, argumentsFor, overrides, calls, store } = fixture(t);
  const op = folderAttachmentDetail.right.id;
  const input = await argumentsFor(op);
  const other = await argumentsFor("mail.attachments.get");
  const folder = { folderId: input.folderId };
  overrides.push({ value: [{ id: "Other=", subject: null, isRead: false, isDraft: false, parentFolderId: folderId }] });
  const another = (await reader.read(grant, "mail.folders.messages", folder)).items[0]?.id;
  calls.length = 0;
  for (const patch of [{ attachmentId: other.attachmentId }, { messageId: another }]) {
    await assert.rejects(reader.read(grant, op, { ...input, ...patch }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  const size = store.size;
  const before = { id: messageId, parentFolderId: folderId };
  const moved = { ...before, parentFolderId: "New=" };
  overrides.push(moved);
  await assert.rejects(reader.read(grant, op, input), { code: "provider_error" });
  assert.equal(calls.length, 1);
  overrides.push(before, { ...attachment, lastModifiedDateTime: null }, moved);
  await assert.rejects(reader.read(grant, op, input), { code: "provider_error" });
  assert.equal(calls.length, 4);
  assert.equal(store.size, size);
});
