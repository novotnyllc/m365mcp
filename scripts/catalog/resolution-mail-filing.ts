import assert from "node:assert/strict";
import type { Action } from "./resolution-actions.ts";
import type { ChangeTransport, Resolution, SiblingProof } from "./resolution.ts";

const assign = "mail.folders.categorize";
const mark = "mail.folders.flag";
const create = "mail.rules.createCategory";
const inbox = "/me/mailFolders/inbox/messageRules";
const update = "v1.0:me.mailFolders.UpdateMessages";
const folder = "beta:me.GetMailFolders";
const message = "v1.0:me.mailFolders.GetMessages";
const category = "v1.0:me.outlook.GetMasterCategories";
const list = "v1.0:api/mailfolder-list-messagerules.md#GET " + inbox;
const detail = "v1.0:api/messagerule-get.md#GET " + inbox + "/{}";
const order = ["id", "displayName", "sequence", "isEnabled"];

export const filingPair = (source: string) => source === update;
export function verifyFilingPair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  assert(first.sourceId === update && first.kind === "selected" && second.sourceId === update &&
    first.transportId === assign && second.transportId === mark && first.method === "PATCH" && second.method === "PATCH" &&
    first.scope === "Mail.ReadWrite" && second.scope === first.scope && first.path === second.path &&
    first.familyEffect === "write" && second.familyEffect === first.familyEffect);
  const a = JSON.parse(first.preconditions);
  const b = JSON.parse(second.preconditions);
  assert.deepEqual(a.consumes.folderId, b.consumes.folderId);
  assert.deepEqual(a.consumes.messageId, b.consumes.messageId);
  assert.deepEqual(Object.keys(a.body), ["categories"]);
  assert.deepEqual(Object.keys(b.body), ["flag"]);
}

type Proof = [suffix: string, sourceId: string, documentation: string, fields: string[], guard: object];
export function filingProof(t: ChangeTransport): Action | undefined {
  if (![assign, mark, create].includes(t.id)) return;
  const rule = t.id === create;
  const sourceId = rule ? "v1.0:api/mailfolder-post-messagerules.md#POST " + inbox : update;
  const p = JSON.parse(t.preconditions);
  assert(t.authority === t.id && t.role === "change" && t.effect === "write" && t.method === (rule ? "POST" : "PATCH") &&
    t.version === "v1.0" && t.target === "me" && t.operationId === (rule ? sourceId : "me.mailFolders.UpdateMessages") &&
    t.path === (rule ? inbox : "/me/mailFolders/{mailFolder-id}/messages/{message-id}") &&
    t.scope === (rule ? "MailboxSettings.ReadWrite" : "Mail.ReadWrite") &&
    t.documentation === (rule ? "mailfolder-post-messagerules" : "message-update") &&
    t.paging === "single" && p.status === (rule ? 201 : 200) && p.guard === (rule ? "appendDisabled" : "etag") &&
    p.receiptRevision === "graph:change-receipt:v2" && p.revision === "1" && p.args.additionalProperties === false);
  assert.deepEqual(JSON.parse(t.projection), { status: "Completed" });
  assert.deepEqual(p.requiresRights, rule ? ["mail.rules.list"] : []);
  assert.deepEqual(p.consumes, {
    ...(!rule && { folderId: { kind: "mail.folder", from: ["mail.folders.get"] },
      messageId: { kind: "mail.folderMessage", from: ["mail.folders.message"], parents: ["folderId"] } }),
    ...(t.id !== mark && { categoryId: { kind: "mail.category", from: ["mail.categories.get"] } }),
  });
  assert.deepEqual(p.body, rule ? { isEnabled: false, sequence: "append", displayName: "displayName",
    conditions: { subjectContains: ["subjectContains"] }, actions: { assignCategories: ["categoryId"], stopProcessingRules: false } } :
    t.id === mark ? { flag: { flagStatus: "flagStatus" } } : { categories: "add-or-remove-one" });
  const inputs = rule ? ["categoryId", "displayName", "subjectContains"] :
    ["folderId", "messageId", ...(t.id === mark ? ["flagStatus"] : ["categoryId", "action"])];
  assert.deepEqual(p.args.required, inputs);
  assert.deepEqual(Object.keys(p.args.properties), inputs);
  for (const key of Object.keys(p.consumes)) {
    assert.equal(p.args.properties[key].pattern, "^ref_([A-Za-z0-9_-]{22,128})\\.([A-Za-z0-9_-]{22})$");
  }
  if (t.id === mark) assert.deepEqual(p.args.properties.flagStatus.enum, ["flagged", "notFlagged"]);
  if (t.id === assign) assert.deepEqual(p.args.properties.action.enum, ["add", "remove"]);
  const rows: Proof[] = [];
  if (t.id !== mark) rows.push([".category", category, "outlookcategory-get", ["id", "displayName"], { id: "categoryId", verifyAfter: true }]);
  if (rule) {
    rows.push([".rules", list, "mailfolder-list-messagerules", order, { complete: true, contiguous: true }],
      [".saved", detail, "messagerule-get", [...order, "hasError", "isReadOnly", "conditions", "actions", "exceptions"],
        { id: "receipt", after: 201, isEnabled: false }],
      [".after", list, "mailfolder-list-messagerules", order, { after: 201, appendedOnly: true }]);
  } else {
    const fields = ["id", "parentFolderId", "conversationId", "subject", "receivedDateTime", "from", "changeKey", "isDraft",
      t.id === mark ? "flag" : "categories"];
    rows.push([".root", folder, "mailfolder-get", ["id"], { alias: "msgfolderroot" }],
      [".folder", folder, "mailfolder-get", ["id", "parentFolderId", "displayName", "isHidden"],
        { id: "folderId", bound: 12, isHidden: false }],
      [".message", message, "message-get", fields, { id: "messageId", parent: "folderId", isDraft: false, etag: true }],
      [".saved", message, "message-get", fields, { id: "messageId", parent: "folderId", after: 200, changedVersion: true }]);
  }
  assert.deepEqual(p.preflights, t.preflights);
  assert.equal(t.preflights.length, rows.length);
  return { topic: "Mail", effect: rule ? "automate future mail" : "write", sourceId,
    checks: rows.map(([suffix, sourceId, documentation, projection, guard], index) => {
      const read = t.preflights[index]!;
      const scope = sourceId === message || sourceId === folder ? "Mail.ReadBasic" : "MailboxSettings.Read";
      assert(read.id === t.id + suffix && read.authority === t.id && read.consumer === t.operationId &&
        read.version === (sourceId === folder ? "beta" : "v1.0") && read.scope === scope && read.documentation === documentation &&
        read.target === "me" && sourceId === (sourceId.includes(":api/") ? read.operationId : read.version + ":" + read.operationId));
      assert.deepEqual(JSON.parse(read.preconditions), guard);
      assert.deepEqual(JSON.parse(read.projection), projection);
      return { suffix, sourceId, scope, documentation, ...(sourceId === list && { paging: "page" as const }) };
    }) };
}
