import { createHash } from "node:crypto";
import { z } from "zod";
import { smtp } from "./calendar-guard.ts";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const lookup = "mail.shared.lookup";
const scope = "User.Read.All";
export const memberFields = ["userType", "externalUserState", "creationType"] as const;
export const inboxSegment = "mailfolders('Inbox')";
const inbox = "/users/{user-id}/" + inboxSegment;
const source = "v1.0:concepts/outlook-share-messages-folders.md#GET /users/{}/" + inboxSegment;
const userId = { kind: "mail.sharedPeer", from: [lookup] };
const folderId = { kind: "mail.sharedInbox", from: ["mail.shared.inbox"], parents: ["userId"] };
const messageId = { kind: "mail.sharedMessage", from: ["mail.shared.messages"], parents: ["userId", "folderId"] };
const summary = { id: "id", subject: { nullable: "string" }, categories: ["string"], flag: { nullable: { flagStatus: "string" } } };
const helper = {
  operationId: "users.user.GetUser", method: "GET", version: "v1.0", path: "/users/{user-id}",
  documentation: "user-get", scope, authority: lookup, body: null, select: ["id", "mail", ...memberFields],
} as const;

function requireSpec(valid: unknown): asserts valid {
  if (!valid) throw new Error("Invalid delegated Inbox contract");
}

export function validateLookup(spec: ReadSpec, authority: string, kind: string) {
  requireSpec(spec.method === "GET" && spec.version === "v1.0" && spec.target === "users" &&
    spec.op === authority && spec.scope === scope && !spec.skipSelect && !spec.skipTop && !spec.pagingKey &&
    !spec.expandParent && !spec.sharedMailbox && !spec.binary &&
    spec.path === "/users" && spec.operationId === "users.user.ListUser" && spec.documentation === "user-list" &&
    spec.paging === "page" && !spec.consumes && !spec.matchArgs && spec.produces?.kind === kind && spec.produces.field === "id" &&
    spec.args?.email === "smtp" && spec.filter?.field === "mail" && spec.filter.op === "eq" && spec.filter.arg === "email" &&
    JSON.stringify(spec.fields) === JSON.stringify({ id: "guid", displayName: "string", mail: "string" }));
}

export function sharedMailPolicy(spec: ReadSpec, bound: Set<string>) {
  // validateTeams has already checked the exact route and signed-in account
  // binding. Chat messages are not Outlook messages.
  const chatMessages = spec.method === "GET" && spec.teamsSelf && spec.source === "Teams" &&
    /^\/users\/\{user-id\}\/chats\/\{chat-id\}\/messages(?:\/|$)/.test(spec.path);
  const protectedKind = (kind?: string) => kind?.startsWith("mail.shared");
  if (!spec.op.startsWith("mail.shared.") && !protectedKind(spec.produces?.kind) &&
      !Object.values(spec.consumes ?? {}).some(rule => protectedKind(rule.kind)) &&
      !("sharedMailbox" in spec || "sharedMailboxMember" in spec) && spec.scope !== "Mail.Read.Shared" &&
      !(spec.target === "users" && (!chatMessages && /\/(?:mailfolders|messages)\b/i.test(spec.path) ||
        spec.path === "/users" && spec.scope !== "User.ReadBasic.All" && !("sharedMember" in spec)))) return;
  requireSpec(spec.method === "GET" && spec.version === "v1.0" && spec.target === "users" &&
    !spec.skipTop && !spec.skipSelect && !spec.pagingKey && !spec.expandParent && spec.produces?.field === "id");
  if (spec.op === lookup) {
    requireSpec(spec.sharedMailboxMember === true);
    validateLookup(spec, lookup, userId.kind);
    return;
  }

  const folder = spec.op === "mail.shared.inbox";
  const preview = spec.op === "mail.shared.preview";
  const detail = spec.op === "mail.shared.message" || preview;
  const suffix = folder ? "" : detail ? "/messages/{message-id}" : "/messages";
  const address = { emailAddress: { address: "string" } };
  const fields = preview ? { id: "id", subject: summary.subject, from: address, sender: address,
    receivedDateTime: "string", isDraft: "boolean", bodyPreview: "string" } : folder ? { id: "id", displayName: "string", totalItemCount: "number", unreadItemCount: "number" } :
    detail ? { ...summary, isRead: "boolean", isDraft: "boolean", hasAttachments: "boolean" } : summary;
  requireSpec(spec.sharedMailbox === true && !spec.sharedMailboxMember && !spec.filter &&
    (folder || detail || spec.op === "mail.shared.messages") && spec.scope === "Mail.Read.Shared" &&
    spec.path === inbox + suffix && spec.documentation === "outlook-share-messages-folders" &&
    spec.operationId === source + suffix.replace("{message-id}", "{}") &&
    spec.paging === (folder || detail ? "single" : "page") &&
    spec.ids?.["user-id"] === "userId" && spec.args?.userId === "guid" &&
    (!detail || spec.ids["message-id"] === "messageId" && spec.args.messageId === "id") &&
    (folder ? !spec.matchArgs : spec.args.folderId === "id" && spec.matchArgs?.parentFolderId === "folderId" &&
      Object.keys(spec.matchArgs).length === 1) && spec.produces.kind === (folder ? folderId.kind : messageId.kind) &&
    JSON.stringify(spec.fields) === JSON.stringify(fields) &&
    JSON.stringify(spec.consumes) === JSON.stringify(folder ? { userId } : detail ? { userId, folderId, messageId } : { userId, folderId }));
  if (!folder) bound.add("folderId");
  return [{ ...helper, consumer: spec.operationId }];
}

const sender = z.object({ emailAddress: z.object({ address: smtp }) });
const excerpt = z.object({
  isDraft: z.literal(false), from: sender, sender, receivedDateTime: z.iso.datetime(),
  bodyPreview: z.string().refine(value => [...value].length <= 255),
});
export function checkInboxPreview(item: unknown) {
  if (!excerpt.safeParse(item).success) throw new GraphError("provider_error");
}

type Identity = { oid?: string; tid?: string };
export function memberAccount(identity: Identity | undefined, user?: unknown) {
  if (!identity || !identifiers.guid.safeParse(identity.oid).success || !identifiers.guid.safeParse(identity.tid).success ||
      identity.oid?.toLowerCase() === String(user).toLowerCase()) throw new GraphError("unavailable");
}

// An exact work/school directory match proves membership, not delegation.
// Exchange must still allow each Inbox request. Only the digest enters the sealed reference.
export function memberDigest(row: unknown, identity?: Identity) {
  if (!object(row) || row.userType !== "Member" || row.externalUserState !== null || row.creationType !== null ||
      !identifiers.guid.safeParse(row.id).success || !smtp.safeParse(row.mail).success ||
      (row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.user") ||
      ["@odata.nextLink", "@odata.deltaLink", "@removed", "value", "error"].some(key => Object.hasOwn(row, key))) {
    throw new GraphError("provider_error");
  }
  memberAccount(identity, row.id);
  return createHash("sha256").update(JSON.stringify([row.id, row.mail])).digest("base64url");
}

export function memberHelper(consumer: string, authority: string) {
  return { ...helper, consumer, authority, select: [...helper.select, "accountEnabled"] };
}

export function mailboxProbe(user: unknown, identity?: Identity, authority = lookup) {
  memberAccount(identity, user);
  if (typeof user !== "string" || !identifiers.guid.safeParse(user).success) throw new GraphError("invalid_arguments");
  const url = new URL("https://graph.microsoft.com/v1.0/users/" + user);
  const enabled = authority !== lookup;
  url.searchParams.set("$select", (enabled ? [...helper.select, "accountEnabled"] : helper.select).join(","));
  return {
    authority, url: url.href,
    verify(row: unknown, digest: string) {
      if (!object(row) || row.id !== user || typeof row.mail !== "string" ||
          (enabled && row.accountEnabled !== true) || memberDigest(row, identity) !== digest) {
        throw new GraphError("provider_error");
      }
      return row.mail;
    },
  };
}
