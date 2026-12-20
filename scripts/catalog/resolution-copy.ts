import assert from "node:assert/strict";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";
import type { Source } from "./families.ts";

export const copyId = "v1.0:me.messages.message.copy";
export const copyMessage = "v1.0:me.GetMessages";
export const copyFolder = "v1.0:me.GetMailFolders";

// These reads already have independent entries in the lock. Do not add
// another catalog row, grant or callable read for a copy check.
export function copyLookup(id: string, auxiliary: readonly Source[]) {
  assert(id === copyMessage || id === copyFolder, "unexpected copy lookup");
  const message = id === copyMessage;
  const rows = auxiliary.filter(row => row.id === id);
  const row = rows[0];
  assert(rows.length === 1 && row?.kind === "operation" && row.topic === "Mail" && row.version === "v1.0" &&
    row.method === "GET" && row.selector === "me" && !row.body && row.id === "v1.0:" + row.operationId &&
    row.path === (message ? "/me/messages/{message-id}" : "/me/mailFolders/{mailFolder-id}") &&
    row.documentation.includes(message ? "message-get" : "mailfolder-get") && row.scopes.includes("Mail.Read"),
  "unverified locked copy lookup");
  return { source: row, group: { topic: "Mail", effect: "read", status: "review" } };
}

export function copyAliases(page: string) {
  assert(page.includes("the well-known folder names from the table below when accessing these folders.") &&
    page.includes("| deleteditems | The folder items are moved to when they're deleted.") &&
    page.includes('| msgfolderroot | The "Top of Information Store" folder.'), "review well-known folder checks");
}

const address = { emailAddress: { address: "string" } };
const messageProjection = { id: "id", subject: "string", changeKey: "string", parentFolderId: "id",
  isDraft: "boolean", conversationId: "string", internetMessageId: "string", from: address, sender: address, hasAttachments: "boolean" };
const checks = [
  [".preflight", copyMessage, { id: "messageId", isDraft: false }, messageProjection],
  [".root", copyFolder, { alias: "msgfolderroot" }, { id: "id" }],
  [".deleted", copyFolder, { alias: "deleteditems" }, { id: "id" }],
  [".ancestor", copyFolder, { bound: 12, isHidden: false, excludeDeletedDestination: true },
    { id: "id", displayName: "string", parentFolderId: "id", isHidden: "boolean" }],
  [".verify", copyMessage, { id: "messageId", after: 201, unchanged: true }, messageProjection],
] as const;

export function copyProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  assert(t.id === "mail.copy" && t.authority === t.id && t.effect === "write" && t.method === "POST" &&
    t.version === "v1.0" && t.target === "me" && t.operationId === "me.messages.message.copy" &&
    t.path === "/me/messages/{message-id}/copy" && t.scope === "Mail.ReadWrite" && t.documentation === "message-copy" &&
    t.paging === "single" && p.revision === "2" && p.assurance === "returnedCopyMetadataAndSourceVersion" &&
    p.status === 201 && p.receiptRevision === "graph:change-receipt:v2" &&
    p.args?.type === "object" && p.args.additionalProperties === false && t.preflights.length === checks.length,
  "unverified message copy");
  assert.deepEqual(JSON.parse(t.projection), { status: "Accepted" });
  assert.deepEqual(p.body, { destinationId: "destinationId" });
  assert.deepEqual(p.requiresRights, ["mail.read"]);
  assert.deepEqual(p.consumes, { messageId: { kind: "mail.message", from: ["mail.messages.targets"] },
    destinationId: { kind: "mail.folder", from: ["mail.folders.get"] } });
  assert.deepEqual(p.args.required, ["messageId", "destinationId"]);
  assert.deepEqual(Object.keys(p.args.properties), p.args.required);
  for (const key of p.args.required) {
    const arg = p.args.properties[key];
    assert(arg.type === "string" && arg.pattern === "^ref_([A-Za-z0-9_-]{22,128})\\.([A-Za-z0-9_-]{22})$", "unsealed copy input");
  }
  assert.deepEqual(p.preflights, t.preflights);
  return { topic: "Mail", effect: "copy", sourceId: copyId,
    checks: checks.map(([suffix, sourceId, guard, projection], index) => {
      const read = t.preflights[index]!;
      const documentation = sourceId === copyMessage ? "message-get" : "mailfolder-get";
      assert(read.id === t.id + suffix && read.authority === t.id && read.consumer === t.operationId &&
        read.version === "v1.0" && read.scope === "Mail.Read" && read.documentation === documentation &&
        sourceId === "v1.0:" + read.operationId, "incorrect copy helper");
      assert.deepEqual(JSON.parse(read.preconditions), guard);
      assert.deepEqual(JSON.parse(read.projection), projection);
      return { suffix, sourceId, scope: "Mail.Read", documentation };
    }) };
}
