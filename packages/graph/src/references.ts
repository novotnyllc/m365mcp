import { vocabularyConsumers } from "./site-vocabulary.ts";
import { columnConsumers, type ColumnPlacement } from "./site-placement.ts";
import { createHash, randomBytes } from "node:crypto";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { referencePattern } from "./reference-format.ts";
import { GraphError } from "./mail.ts";
import { fileStamp, type FileStamp } from "./file-evidence.ts";
import { fieldName } from "./projection.ts";
import type { GraphGrant, CursorStore } from "./transport.ts";

type Producer = { field: string; kind: string; as?: "nameRef" | "chartRef" };
export type Consumes = Readonly<Record<string, {
  kind: string; from: readonly string[]; parents?: readonly string[]; global?: true;
}>>;
export type ReferenceRules = { produces?: Producer; consumes?: Consumes };

export { referencePattern, referenceExample } from "./reference-format.ts";
const ttl = 600_000;
const stamp = z.strictObject({ id: z.string(), revision: z.string(), limits: z.string() });
type Stamp = z.infer<typeof stamp>;
const digestStamp = z.string().regex(/^[A-Za-z0-9_-]{43}$/).optional();
const record = z.strictObject({
  type: z.literal("graph-reference-v1"), binding: z.string(), expiresAt: z.int(),
  producer: stamp, ancestors: z.array(stamp).max(16), kind: z.string(), parents: z.string(),
  items: z.array(z.strictObject({ notePage: digestStamp, sharing: digestStamp, channelMember: digestStamp, tagUser: digestStamp, library: digestStamp, entry: digestStamp, directory: digestStamp, root: digestStamp, peer: digestStamp, workbook: digestStamp,
    file: fileStamp.optional(), business: z.literal(true).optional(),
    key: z.string().regex(/^[A-Za-z0-9_-]{22}$/), value: z.string().max(514) })).min(1).max(10),
});

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function binding(grant: GraphGrant) {
  return digest([grant.identity.tid, grant.identity.oid, grant.clientId, grant.lineage,
    grant.generation, grant.revision, grant.rev, grant.policyVersion]);
}

function parents(keys: readonly string[], args: Record<string, unknown>) {
  return digest([...keys].sort().map(key => {
    if (!Object.hasOwn(args, key) || typeof args[key] !== "string") throw new GraphError("invalid_arguments");
    return [key, args[key]];
  }));
}

function invalid(): never {
  throw new GraphError("invalid_arguments");
}

export function validateConsumers(consumes: Consumes, ids: readonly string[], detail?: "teams.replyHostedItem" | ColumnPlacement | { vocabulary: string }) {
  const keys = Object.keys(consumes);
  // Each five-receipt exception is bound to one exact ancestor chain.
  const pinned = typeof detail === "object" ? vocabularyConsumers(detail.vocabulary, consumes) : columnConsumers(detail ?? "", consumes);
  if (!keys.length || keys.length > 4 && !pinned && (detail !== "teams.replyHostedItem" ||
      keys.join(",") !== "teamId,channelId,messageId,replyId,hostedId" ||
      consumes.hostedId?.kind !== "teams.replyHosted" ||
      consumes.hostedId.parents?.join(",") !== "teamId,channelId,messageId,replyId")) invalid();
  for (const [key, rule] of Object.entries(consumes)) {
    const paths = rule.parents ?? [];
    if (!fieldName(key) || !ids.includes(key) || !rule.kind || !Array.isArray(rule.from) ||
      !rule.from.length || rule.from.length > 32 || rule.from.some(op => typeof op !== "string" || !op) ||
      (rule.global !== undefined && (rule.global !== true || paths.length || ids.length !== 1)) ||
      paths.some(parent => parent === key || !ids.includes(parent)) || new Set(paths).size !== paths.length) invalid();
  }
}

function open(raw: string | undefined) {
  if (!raw || raw.length > 16_384) invalid();
  try {
    return record.parse(parseUniqueJSON(raw));
  } catch {
    invalid();
  }
}

// Only the trusted registry supplies the consumer rules. Sealed records retain IDs and
// authority stamps, never the returned rows. One lookup per argument, bounded by validateConsumers.
export async function resolveReferences(grant: GraphGrant, store: CursorStore, consumes: Consumes,
  args: Record<string, unknown>, active: (stamp: Stamp) => boolean) {
  grant.recheck();
  const account = binding(grant);
  const resolved = { ...args };
  const files = new Map<string, FileStamp>();
  const business = new Set<string>();
  const sharing = new Map<string, string>();
  const channelMembers = new Map<string, string>();
  const notePages = new Map<string, string>();
  const tagUsers = new Map<string, string>();
  const libraries = new Map<string, string>();
  const entries = new Map<string, string>();
  const directories = new Map<string, string>();
  const roots = new Map<string, string>();
  const peers = new Map<string, string>();
  const workbooks = new Map<string, string>();
  const ancestors = new Map<string, Stamp>();
  let expiresAt = Infinity;
  const checks: (() => void)[] = [];
  const inputs = Object.entries(consumes).map(([arg, rule]) => {
    const value = args[arg];
    const [, cursor, key] = typeof value === "string" ? referencePattern.exec(value) ?? [] : [];
    if (!cursor || !key) invalid();
    return { arg, rule, cursor, key };
  });
  for (const { arg, rule, cursor, key } of inputs) {
    const saved = open(await store.get(grant.lineage, cursor));
    if (saved.binding !== account || saved.expiresAt > Date.now() + ttl ||
        saved.kind !== rule.kind || !rule.from.includes(saved.producer.id)) invalid();
    const item = saved.items.find(candidate => key === candidate.key);
    if (!item) invalid();
    resolved[arg] = item.value;
    if (item.file) files.set(arg, Object.freeze(item.file));
    if (item.business) business.add(arg);
    if (item.sharing) sharing.set(arg, item.sharing);
    if (item.channelMember) channelMembers.set(arg, item.channelMember);
    if (item.notePage) notePages.set(arg, item.notePage);
    if (item.tagUser) tagUsers.set(arg, item.tagUser);
    if (item.library) libraries.set(arg, item.library);
    if (item.entry) entries.set(arg, item.entry);
    if (item.directory) directories.set(arg, item.directory);
    if (item.root) roots.set(arg, item.root);
    if (item.peer) peers.set(arg, item.peer);
    if (item.workbook) workbooks.set(arg, item.workbook);
    expiresAt = Math.min(expiresAt, saved.expiresAt);
    for (const issuer of [saved.producer, ...saved.ancestors]) {
      const prior = ancestors.get(issuer.id);
      if (prior && (prior.revision !== issuer.revision || prior.limits !== issuer.limits)) invalid();
      ancestors.set(issuer.id, issuer);
    }
    if (!rule.global) checks.push(() => {
      if (saved.parents !== parents(rule.parents ?? [], resolved)) invalid();
    });
  }
  for (const check of checks) check();
  if (ancestors.size > 16) invalid();
  function recheck() {
    grant.recheck();
    if (binding(grant) !== account || Date.now() >= expiresAt) invalid();
    for (const issuer of ancestors.values()) if (!active(issuer)) throw new GraphError("unavailable");
  }
  recheck();
  return { args: resolved, expiresAt, business, files, sharing, channelMembers, notePages, tagUsers, libraries, entries, workbooks, peers, roots, directories, ancestors: [...ancestors.values()], recheck };
}

// All IDs in a page share one bounded sealed record. An independent random suffix
// lets the caller present just one reference without selecting siblings by ordinal.
export async function issueReferences(grant: GraphGrant, store: CursorStore, right: Stamp,
  produces: Producer, keys: readonly string[], args: Record<string, unknown>, items: Record<string, unknown>[],
  proof: { expiresAt: number; recheck(): void; ancestors: Stamp[] }, evidence?: { notePage?: string; sharing?: string; channelMember?: string; tagUser?: string; library?: string; entry?: string; directory?: string; root?: string; peer?: string; workbook?: string; business?: true; file?: FileStamp }[]) {
  if (!items.length) return;
  const refs = items.map((row, index) => {
    const value = row[produces.field];
    if (typeof value !== "string") throw new GraphError("provider_error");
    return { key: randomBytes(16).toString("base64url"), value, ...evidence?.[index] };
  });
  const { expiresAt, ancestors, recheck } = proof;
  const { id, revision, limits } = right;
  const value = JSON.stringify({ type: "graph-reference-v1", binding: binding(grant), expiresAt,
    producer: { id, revision, limits }, ancestors, kind: produces.kind,
    parents: parents(keys, args), items: refs });
  if (new TextEncoder().encode(value).length > 16_384) throw new GraphError("too_large");
  recheck();
  const cursor = await store.put(grant.lineage, value, expiresAt, recheck);
  recheck();
  if (!/^[A-Za-z0-9_-]{22,128}$/.test(cursor)) throw new GraphError("provider_error");
  items.forEach((row, i) => { row[produces.as ?? produces.field] = "ref_" + cursor + "." + refs[i]?.key; });
}
