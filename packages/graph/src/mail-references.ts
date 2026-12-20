import { createHash, randomBytes } from "node:crypto";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { GraphError, conversation, id, rights } from "./mail.ts";
import { effectRights } from "./mail-effect-contracts.ts";
import { referencePattern } from "./reference-format.ts";
import type { CursorStore, GraphGrant } from "./transport.ts";

const folderReads = ["mail.folders", "mail.children"];
const messageReads = ["mail.list", "mail.unread", "mail.search", "mail.thread", "mail.get", "mail.folderMessages"];
const changes = ["mail.move", "mail.createDraft", "mail.createReply", "mail.editDraft"];
const ttl = 600_000;
const token = z.string().regex(/^[\w-]{22}$/);
const item = z.strictObject({
  key: token, value: z.string().regex(id), threadKey: token.optional(), thread: z.string().regex(conversation).optional(),
});
const page = z.strictObject({
  type: z.literal("mail-references-v2"), account: z.string(), expiresAt: z.int(), op: z.string(),
  revision: z.string(), parent: z.string().regex(id).optional(), items: z.array(item).min(1).max(10),
});
type Kind = "message" | "conversation" | "folder";
export type MailProof = {
  id: string; thread?: string; parent?: string; expiresAt: number; recheck(): void;
};

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function account(grant: GraphGrant) {
  return digest([grant.identity.tid, grant.identity.oid, grant.clientId, grant.lineage,
    grant.generation, grant.revision, grant.rev, grant.policyVersion]);
}

function issuer(grant: GraphGrant, op: string) {
  const right = changes.includes(op) ? effectRights.find(item => item.id === op) :
    messageReads.includes(op) || folderReads.includes(op) ? rights[0] : undefined;
  if (!right || !grant.rights.some(r => r.id === right.id && r.revision === right.revision &&
    r.effect === right.effect && right.scopes.every(scope => r.scopes.includes(scope)))) throw new GraphError("unavailable");
  return right.revision;
}

function invalid(): never {
  throw new GraphError("invalid_arguments");
}

// One sealed record per page. Conversation and message keys are independently
// random so a caller cannot use one as the other or choose an adjacent row.
export async function resolveMail(grant: GraphGrant, store: CursorStore, value: unknown, kind: Kind): Promise<MailProof> {
  grant.recheck();
  const [, handle, key] = typeof value === "string" ? referencePattern.exec(value) ?? [] : [];
  if (!handle || !key) invalid();
  const raw = await store.get(grant.lineage, handle);
  if (!raw || raw.length > 16_384) invalid();
  let saved: z.infer<typeof page>;
  try {
    saved = page.parse(parseUniqueJSON(raw));
  } catch {
    invalid();
  }
  const folder = folderReads.includes(saved.op);
  if (folder !== (kind === "folder") || (kind === "conversation" && !messageReads.includes(saved.op))) invalid();
  const entry = saved.items.find(row => (kind === "conversation" ? row.threadKey : row.key) === key);
  const target = kind === "conversation" ? entry?.thread : entry?.value;
  if (!target || (saved.op === "mail.move" && (!entry?.thread || !saved.parent))) invalid();
  const { expiresAt } = saved;
  function recheck() {
    grant.recheck();
    if (saved.account !== account(grant) || expiresAt <= Date.now() || expiresAt > Date.now() + ttl) invalid();
    if (issuer(grant, saved.op) !== saved.revision) throw new GraphError("unavailable");
  }
  recheck();
  return { id: target, expiresAt, recheck, parent: kind === "conversation" ? undefined : saved.parent, thread: entry?.thread };
}

const keys = new WeakMap<Record<string, unknown>, string>();
export function mailItemKey(row: Record<string, unknown>) { return keys.get(row); }

export async function issueMail(grant: GraphGrant, store: CursorStore, op: string, rows: Record<string, unknown>[],
  expiresAt: number, verify: () => void, parent?: string) {
  if (!rows.length) return;
  const owner = account(grant);
  const revision = issuer(grant, op);
  const thread = messageReads.includes(op);
  const items = rows.map(row => ({
    key: randomBytes(16).toString("base64url"), value: row.id,
    ...(thread && { threadKey: randomBytes(16).toString("base64url") }),
    ...((thread || op === "mail.move") && { thread: row.conversationId }),
  }));
  const data = page.safeParse({ type: "mail-references-v2", account: owner, expiresAt, op, revision, parent, items });
  if (!data.success || op === "mail.move" && !parent ||
    (thread || op === "mail.move") && data.data.items.some(item => !item.thread)) throw new GraphError("provider_error");
  const body = JSON.stringify(data.data);
  if (body.length > 16_384) throw new GraphError("too_large");
  function recheck() {
    verify();
    if (owner !== account(grant) || issuer(grant, op) !== revision || Date.now() >= expiresAt) throw new GraphError("unavailable");
  }
  recheck();
  const handle = await store.put(grant.lineage, body, expiresAt, recheck);
  recheck();
  if (!/^[\w-]{22,128}$/.test(handle)) throw new GraphError("provider_error");
  rows.forEach((row, index) => {
    const entry = data.data.items[index]!;
    keys.set(row, digest([owner, entry.value]));
    row.id = "ref_" + handle + "." + entry.key;
    if (thread) row.conversationId = "ref_" + handle + "." + entry.threadKey;
  });
}
