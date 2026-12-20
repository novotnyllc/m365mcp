import assert from "node:assert/strict";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";
import type { Source } from "./families.ts";

export const draftIdentity = "v1.0:me.user.GetUser";
export const draftAction = (id: string) => id === "mail.createReplyAll" || id === "mail.createForward";
const get = "v1.0:me.GetMessages";
const folder = "v1.0:me.GetMailFolders";
const attachments = "v1.0:me.messages.ListAttachments";

export function identityLookup(auxiliary: readonly Source[]) {
  const rows = auxiliary.filter(row => row.id === draftIdentity);
  const row = rows[0];
  assert(rows.length === 1 && row?.kind === "operation" && row.topic === "Sign-in" && row.version === "v1.0" &&
    row.method === "GET" && row.selector === "me" && row.path === "/me" && !row.body &&
    row.operationId === "me.user.GetUser" && row.documentation.includes("user-get") && row.scopes.includes("User.Read"),
  "unverified authenticated mailbox");
  return { source: row, group: { topic: "Sign-in", effect: "read", status: "review" } };
}

export function draftReferences(page: (slug: string) => string, resource: string) {
  assert(resource.includes("GET /me/mailFolders/drafts") && resource.includes("| drafts | The folder that contains unsent messages."));
  for (const [slug, action] of [["message-createreplyall", "createReplyAll"], ["message-createforward", "createForward"]] as const) {
    const body = page(slug);
    assert(body.includes("POST /me/messages/{id}/" + action) && body.includes("201 Created") &&
      body.includes("either a comment or the **body** property") && body.includes("in a subsequent operation") &&
      body.includes(action === "createReplyAll" ? "**replyTo**" : "**toRecipients**"));
  }
  assert(page("message-get").includes('Preference-Applied: outlook.body-content-type="text"') &&
    page("message-list-attachments").includes("GET /me/messages/{id}/attachments"));
}

const fields = ["id", "parentFolderId", "changeKey", "conversationId", "isDraft", "subject", "body", "from", "sender",
  "replyTo", "toRecipients", "ccRecipients", "bccRecipients", "hasAttachments"];
const source = [...fields, "internetMessageId"];
const prefer = 'outlook.body-content-type="text"';
const checks = [
  [".identity", draftIdentity, ["id", "mail"], { match: "oid", mailbox: "mail" }],
  [".drafts", folder, ["id"], { alias: "drafts" }],
  [".preflight", get, source, { id: "id", prefer, isDraft: false }],
  [".attachments", attachments, ["id"], { id: "id", top: 1, empty: true }],
  [".saved", get, fields, { id: "receipt", prefer, isDraft: true, after: 201 }],
  [".savedAttachments", attachments, ["id"], { id: "receipt", top: 1, empty: true, after: 201 }],
  [".verify", get, source, { id: "id", prefer, unchanged: true, after: 201 }],
] as const;

export function draftProof(t: ChangeTransport): Action {
  const reply = t.id === "mail.createReplyAll";
  const action = reply ? "createReplyAll" : "createForward";
  const p = JSON.parse(t.preconditions);
  assert(draftAction(t.id) && t.authority === t.id && t.effect === "write" && t.method === "POST" &&
    t.version === "v1.0" && t.target === "me" && t.operationId === "me.messages.message." + action &&
    t.path === "/me/messages/{message-id}/" + action && t.scope === "Mail.ReadWrite" &&
    t.documentation === "message-" + action.toLowerCase() && t.paging === "single" &&
    p.status === 201 && p.receiptRevision === "graph:change-receipt:v2" && p.revision === "1" &&
    p.args?.type === "object" && p.args.additionalProperties === false && t.preflights.length === checks.length);
  assert.deepEqual(JSON.parse(t.projection), { status: "Completed" });
  assert.deepEqual(p.requiresRights, ["mail.read"]);
  assert.deepEqual(p.mailReference, { arg: "id", kind: "message", thread: true, revision: "2" });
  assert.deepEqual(p.body, { message: { subject: reply ? "RE: " : "FW: ", body: "text-with-quoted-original",
    toRecipients: "to", ccRecipients: "cc", bccRecipients: [] } });
  assert.equal(p.recipients, reply ? "replyTo-or-from-and-visible-except-self" : "explicit-to-only");
  assert.deepEqual(p.args.required, ["id", "body", "to", "cc"]);
  assert.deepEqual(Object.keys(p.args.properties), p.args.required);
  assert.equal(p.args.properties.id.pattern, "^ref_([A-Za-z0-9_-]{22,128})\\.([A-Za-z0-9_-]{22})$");
  assert.equal(p.args.properties.cc.maxItems, reply ? 50 : 0);
  assert.equal(p.args.properties.to.minItems, 1);
  assert.equal(p.args.properties.to.maxItems, 50);
  assert.equal(p.args.properties.body.maxLength, 16_384);
  assert.deepEqual(p.preflights, t.preflights);
  return { topic: "Mail", effect: "draft", sourceId: "v1.0:" + t.operationId,
    checks: checks.map(([suffix, sourceId, projection, guard], index) => {
      const read = t.preflights[index]!;
      const scope = sourceId === draftIdentity ? "User.Read" : "Mail.Read";
      const documentation = sourceId === draftIdentity ? "user-get" : sourceId === folder ? "mailfolder-get" :
        sourceId === get ? "message-get" : "message-list-attachments";
      assert(read.id === t.id + suffix && read.authority === t.id && read.consumer === t.operationId &&
        read.version === "v1.0" && read.scope === scope && read.documentation === documentation &&
        read.target === "me" && sourceId === "v1.0:" + read.operationId);
      assert.deepEqual(JSON.parse(read.preconditions), guard);
      assert.deepEqual(JSON.parse(read.projection), projection);
      return { suffix, sourceId, scope, documentation, ...(sourceId === attachments && { paging: "page" as const }) };
    }) };
}
