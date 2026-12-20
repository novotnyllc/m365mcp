import assert from "node:assert/strict";
import type { Source } from "./families.ts";
import type { Resolution, SiblingProof, Transport } from "./resolution.ts";

export const directory = "v1.0:users.user.ListUser";
const issuer = "mail.shared.lookup";
const folder = "mail.shared.inbox";
const messages = "mail.shared.messages";
const message = "mail.shared.message";
const preview = "mail.shared.preview";
const slug = "outlook-share-messages-folders";
const root = "/users/{user-id}/mailfolders('Inbox')";
const item = root + "/messages/{message-id}";
export const delegatedMessage = "v1.0:concepts/" + slug + ".md#GET /users/{}/mailfolders('Inbox')/messages/{}";
const routes = new Map([[folder, root], [messages, root + "/messages"], [message, item], [preview, item]]);

export function previewPair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  assert(first.kind === "omission" && second.kind === first.kind && first.sourceId === delegatedMessage &&
    first.sourceId === second.sourceId && first.transportId === message && second.transportId === preview &&
    first.scope === "Mail.Read.Shared" && second.scope === first.scope && first.path === second.path &&
    first.method === "GET" && second.method === "GET" && first.authority === message && second.authority === preview,
    "invalid delegated preview pair");
  assert.deepEqual(JSON.parse(first.preconditions), JSON.parse(second.preconditions));
}
const filter = { field: "mail", op: "eq", arg: "email" };

export function directoryPair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  assert(first.kind === "selected" && first.sourceId === directory && first.transportId === "people.directory.lookup" &&
    first.scope === "User.ReadBasic.All" && second.scope === "User.Read.All" && [issuer, "people.directory.member", "calendar.shared.lookup"].includes(second.transportId) &&
    first.authority === first.transportId && second.authority === second.transportId &&
    first.documentation === "user-list" && second.documentation === "user-list", "invalid directory pair");
  const basic = JSON.parse(first.preconditions);
  assert.deepEqual(basic.filter, filter);
  assert.deepEqual(basic.args, { email: "smtp" });
  assert(!basic.produces && !basic.sharedMailboxMember, "basic directory lookup cannot issue a mailbox reference");
  assert.deepEqual(JSON.parse(first.projection), { displayName: { nullable: "string" }, mail: "string" });
}

// Member verification and delegated Inbox access are separate checks. Neither
// grants access to the other. A valid directory row alone is never delegation.
export function sharedMailEvidence(t: Transport, source: Source, registry: ReadonlyMap<string, Transport>,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  const p = JSON.parse(t.preconditions);
  if (t.id === issuer) {
    assert(source.id === directory && t.authority === t.id && t.path === "/users" && t.version === "v1.0" &&
      t.method === "GET" && t.effect === "read" && t.paging === "page" && t.scope === "User.Read.All" && t.documentation === "user-list" &&
      p.sharedMailboxMember === true && !p.sharedMailbox && !p.sharedMailboxHelpers, "unverified shared mailbox issuer");
    assert.deepEqual(p.args, { email: "smtp" });
    assert.deepEqual(p.filter, filter);
    assert.deepEqual(p.produces, { field: "id", kind: "mail.sharedPeer" });
    assert.deepEqual(JSON.parse(t.projection), { id: "guid", displayName: "string", mail: "string" });
    return;
  }
  const path = routes.get(t.id);
  if (!path) {
    assert(!p.sharedMailboxMember && !p.sharedMailbox && !p.sharedMailboxHelpers &&
      !source.id.startsWith("v1.0:concepts/" + slug + ".md#") && p.produces?.kind !== "mail.sharedPeer",
    "unexpected shared mailbox capability");
    return;
  }
  const detail = t.id === message || t.id === preview;
  const member = registry.get(issuer);
  const expectedId = "v1.0:concepts/" + slug + ".md#GET " + path.replace("{user-id}", "{}").replace("{message-id}", "{}");
  assert(source.kind === "documentation" && source.id === expectedId && source.topic === "Mail" &&
    t.id === t.authority && t.operationId === expectedId && t.path === path && t.target === "users" &&
    t.scope === "Mail.Read.Shared" && t.documentation === slug && t.method === "GET" && t.version === "v1.0" &&
    t.effect === "read" && t.paging === (t.id === messages ? "page" : "single") &&
    p.sharedMailbox === true && !p.sharedMailboxMember && member?.authority === issuer && member.scope === "User.Read.All",
  "unverified shared Inbox request");
  const get = "v1.0:users.user.GetUser";
  const check = lookup(get);
  assert(check?.group.status === "review" && check.group.effect === "read" && check.source.kind === "operation" &&
    check.source.id === get && check.source.method === "GET" && check.source.path === "/users/{user-id}" &&
    check.source.documentation.includes("user-get") && check.source.scopes.includes(member.scope) &&
    pages.get("v1.0:api/user-get.md")?.includes(member.scope), "missing current member check");
  assert.deepEqual(p.sharedMailboxHelpers, [{ operationId: "users.user.GetUser", method: "GET", version: "v1.0",
    path: "/users/{user-id}", documentation: "user-get", scope: member.scope, authority: issuer,
    consumer: expectedId, body: null, select: ["id", "mail", "userType", "externalUserState", "creationType"] }]);
  assert.deepEqual(p.consumes, {
    userId: { kind: "mail.sharedPeer", from: [issuer] },
    ...(t.id !== folder && { folderId: { kind: "mail.sharedInbox", from: [folder], parents: ["userId"] } }),
    ...(detail && { messageId: { kind: "mail.sharedMessage", from: [messages], parents: ["userId", "folderId"] } }),
  });
  assert.deepEqual(p.produces, { field: "id", kind: t.id === folder ? "mail.sharedInbox" : "mail.sharedMessage" });
  assert.deepEqual(p.ids, { "user-id": "userId", ...(detail && { "message-id": "messageId" }) });
  assert.deepEqual(p.args, { userId: "guid", ...(t.id !== folder && { folderId: "id" }), ...(detail && { messageId: "id" }) });
  if (t.id !== folder) assert.deepEqual(p.matchArgs, { parentFolderId: "folderId" });
  const summary = { id: "id", subject: { nullable: "string" }, categories: ["string"], flag: { nullable: { flagStatus: "string" } } };
  const address = { emailAddress: { address: "string" } };
  assert.deepEqual(JSON.parse(t.projection), t.id === preview ?
    { id: "id", subject: summary.subject, from: address, sender: address, receivedDateTime: "string", isDraft: "boolean", bodyPreview: "string" } :
    t.id === folder
    ? { id: "id", displayName: "string", totalItemCount: "number", unreadItemCount: "number" }
    : { ...summary, ...(detail && { isRead: "boolean", isDraft: "boolean", hasAttachments: "boolean" }) });
  return [get];
}
