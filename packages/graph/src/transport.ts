import { driveLink } from "./file-delta.ts";
import { createHash } from "node:crypto";
import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { isReadContract, type ReadContract } from "./contracts.ts";
import { GraphError, id as graphId, object, operations, plan, rights } from "./mail.ts";
import { issueMail, resolveMail } from "./mail-references.ts";
export { mailItemKey } from "./mail-references.ts";
import { profileContentType } from "./people-summary.ts";
import { outlookDeltaLink, outlookNextLink } from "./outlook-delta.ts";
import { mailDeltaLink, mailNextLink } from "./mail-delta.ts";
import { isTaskDelta, taskDeltaLink } from "./task-data.ts";
import { locationPageStamp } from "./onenote-location-media.ts";
import { readMedia, type MediaCall } from "./media.ts";
import { memberDigest } from "./shared-mail.ts";
import { accessMember, tagUser } from "./teams-text.ts";
import { sharingStamp } from "./file-sharing.ts";
import { historyReceipts, libraryInput, libraryReceipts, verifyLibraryHistory } from "./file-locations.ts";
import { ownerRequest } from "./file-owner.ts";
import { namedRoot } from "./root-name.ts";
import { checkNamedFile, listedEvidence, namedFile, rootChecks, rootEvidence } from "./file-evidence.ts";
import { calculationResult, readWorkbook, workbookDigest, type WorkbookCall } from "./workbook.ts";
import { issueReferences, resolveReferences, validateConsumers, type Consumes } from "./references.ts";

export { GraphError };

export type GraphGrant = {
  identity: { tid: string; oid: string };
  clientId: string;
  lineage: string;
  generation: number;
  revision: number;
  rev: string;
  policyVersion: string;
  rights: readonly { id: string; revision: string; effect: string; scopes: readonly string[]; limits?: unknown }[];
  recheck(): void;
  dispatch<T>(id: string, prepare: (bearer: string) => () => Promise<T>): Promise<T>;
};

export type Page = { items: Record<string, unknown>[]; cursor?: string; deltaCursor?: string; complete: boolean };

// Aggregators must recheck the shortest underlying deadline before wrapping a
// continuation or releasing results. Never serialize that deadline to callers.
const deadlines = new WeakMap<Page, number>();
export function pageExpiry(page: Page) {
  return deadlines.get(page) ?? Infinity;
}

// The DO seals values for this grant and invokes recheck synchronously at commit.
export type CursorStore = {
  put(lineage: string, value: string, expiresAt: number, recheck: () => void): Promise<string>;
  get(lineage: string, cursor: string): Promise<string | undefined>;
};

type Sql = { exec(query: string, ...bindings: (string | number)[]): Iterable<Record<string, unknown>> };

// Restart expanded reads after tightening tag membership, reporting labels
// and OneNote resource checks. Existing grants and baseline mail are unchanged.
export const transportRevision = "2";
const cursorPattern = /^[A-Za-z0-9_-]{22,128}$/;
const ttl = 600_000;
const meetingCreate = "meetings.online.create";
const meetingGet = "meetings.online.get";
const meetingFind = "meetings.online.find";
const encoder = new TextEncoder();
const [read] = rights;
type ReadStep = { method: string; single: boolean; body?: string; mailDeltaPrefer?: string; outlookDelta?: "contacts" | "calendar" };

// channel-list-messages also uses a single, percent-encoded token/range array.
// Keep the provider's bytes verbatim. Reject extra fields, escapes and alternate encodings.
function channelToken(url: string, part: string) {
  if (!/^\[\{"token":"\+RID:~[A-Za-z0-9+/=~#:]{1,4096}","range":\{"min":"[0-9A-F]{14}","max":"[0-9A-F]{14}"\}\}\]$/.test(part)) {
    return false;
  }
  const raw = /[?&](?:\$|%24)skiptoken=([^&]+)/.exec(url)?.[1];
  return raw?.replace(/%[0-9a-f]{2}/gi, escape => escape.toUpperCase()) === encodeURIComponent(part);
}

function nextLink(value: unknown, first: URL, code: "invalid_cursor" | "provider_error", pagingKey: string) {
  if (typeof value !== "string" || value.length > 8192 || /[^!-~]|[#;\\]|%(?![0-9a-f]{2})/i.test(value)) {
    throw new GraphError(code);
  }
  // Compare before URL normalization to reject path aliases, alternate authorities and dot segments.
  if (!value.startsWith(first.origin + "/")) throw new GraphError(code);
  const escapes = first.pathname.includes("/sites/") ? /%3d|%3a|%40|%2c/gi : /%3d|%3a|%40/gi;
  const normalize = (s: string) => s.replace(escapes, decodeURIComponent);
  const path = value.slice(first.origin.length).split("?", 1)[0] ?? "";
  if (normalize(path) !== normalize(first.pathname)) throw new GraphError(code);
  const params = new URL(value).searchParams;
  for (const [key, expected] of first.searchParams) {
    if (params.get(key) !== expected) throw new GraphError(code);
  }
  let page = false;
  for (const [key, part] of params) {
    if (params.getAll(key).length !== 1) throw new GraphError(code);
    if (first.searchParams.has(key)) continue;
    const expected = pagingKey === "channel" ? "$skiptoken" : pagingKey;
    if (expected !== "legacy" && expected !== "graph" && key !== expected) throw new GraphError(code);
    if (page || !(key === "$skip" && /^[1-9]\d{0,14}$/.test(part) ||
      (key === "$skiptoken" || (key === "$skipToken" && pagingKey !== "legacy")) &&
      (/^[A-Za-z0-9._~+/-]+={0,2}$/.test(part) || pagingKey === "channel" && channelToken(value, part)))) {
      throw new GraphError(code);
    }
    page = true;
  }
  if (!page) throw new GraphError(code);
  return value;
}

type Delta = "mail" | "outlook" | "task" | "drive" | undefined;

function cursorLinks(kind: Delta) {
  switch (kind) {
    case "drive": return { next: driveLink, delta: driveLink, series: true };
    case "mail": return { next: mailNextLink, delta: mailDeltaLink, series: true };
    case "outlook": return { next: outlookNextLink, delta: outlookDeltaLink, series: true };
    default: return { next: nextLink, delta: taskDeltaLink, series: false };
  }
}

function resume(raw: string | undefined, binding: string, first: URL, pagingKey: string, deltaRead: Delta) {
  try {
    const record = raw && parseUniqueJSON(raw);
    if (object(record) && record.binding === binding && typeof record.expiresAt === "number" && Number.isSafeInteger(record.expiresAt) &&
        record.expiresAt > Date.now() && record.expiresAt <= Date.now() + ttl &&
        typeof record.seen === "number" && Number.isSafeInteger(record.seen) && record.seen >= 0) {
      let series: string | undefined;
      if (cursorLinks(deltaRead).series) {
        if (typeof record.series !== "string" || !/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(record.series)) {
          throw new GraphError("invalid_cursor");
        }
        series = record.series;
      } else if (Object.hasOwn(record, "series")) throw new GraphError("invalid_cursor");
      if (Object.hasOwn(record, "delta")) {
        if (!deltaRead || Object.hasOwn(record, "next")) throw new GraphError("invalid_cursor");
        const link = cursorLinks(deltaRead).delta;
        return { url: link(record.delta, first, "invalid_cursor"), expiresAt: record.expiresAt, seen: 0, series };
      }
      const link = cursorLinks(deltaRead).next;
      return { url: link(record.next, first, "invalid_cursor", pagingKey), expiresAt: record.expiresAt, seen: record.seen, series };
    }
  } catch {
    // Never expose a damaged record, provider URL or a parser excerpt.
  }
  throw new GraphError("invalid_cursor");
}

export function backoff(value: string | null, attempt: number) {
  const fallback = 250 * 2 ** attempt;
  if (!value) return fallback;
  const ms = /^\d+$/.test(value) ? Number(value) * 1000 : Date.parse(value) - Date.now();
  return Number.isSafeInteger(ms) ? Math.max(fallback, ms) : fallback;
}

export function graphObject(response: Response, status: number) {
  return graphResponse(response, status);
}

async function graphResponse(response: Response, status: number, calculation?: WorkbookCall["calculation"]): Promise<Record<string, unknown>> {
  try {
    if (response.status !== status || response.redirected ||
        response.headers.get("content-type")?.split(";")[0]?.trim().toLowerCase() !== "application/json") {
      void response.body?.cancel().catch(() => {});
      throw new GraphError("provider_error");
    }
    const parsed = parseUniqueJSON(await boundedText(response, calculation ? 4096 : 1_048_576));
    if (!object(parsed)) throw new GraphError("provider_error");
    if (calculation) return calculationResult(parsed, calculation);
    if (Object.hasOwn(parsed, "error")) throw new GraphError("provider_error");
    return parsed;
  } catch (error) {
    throw new GraphError(error instanceof Error && error.message === "Body too large" ? "too_large" : "provider_error");
  }
}

export class MailReader {
  readonly pageExpiry = pageExpiry;
  readonly #storeFor: (grant: GraphGrant) => CursorStore;
  readonly #sql: Sql;
  readonly #active = new Map<AbortController, { mailbox: string; lineage: string }>();

  readonly #extra = new Map<string, ReadContract>();

  constructor(storeFor: (grant: GraphGrant) => CursorStore, sql: Sql, extraReads: readonly ReadContract[] = []) {
    for (const contract of extraReads) {
      if (!isReadContract(contract)) throw new Error("Untrusted Graph read contract");
      const { op } = contract.operation;
      if (this.#extra.has(op) || read.id === op || operations.some(item => item.op === op)) {
        throw new Error("Duplicate Graph read operation");
      }
      this.#extra.set(op, contract);
    }
    this.#storeFor = storeFor;
    this.#sql = sql;
    sql.exec(`CREATE TABLE IF NOT EXISTS mail_quota (
      mailbox TEXT, minute INTEGER, requests INTEGER, blocked INTEGER DEFAULT 0,
      PRIMARY KEY(mailbox, minute))`);
  }

  invalidate(lineage: string) {
    for (const [controller, active] of this.#active) {
      if (active.lineage === lineage) controller.abort();
    }
  }

  // Include the entire oldest minute so no rolling ten-minute interval can exceed the limit.
  expire(now: number) {
    this.#sql.exec("DELETE FROM mail_quota WHERE minute < ? AND blocked <= ?", Math.floor(now / 60_000) - 10, now);
  }

  nextExpiry() {
    const [row] = this.#sql.exec("SELECT min(max((minute + 11) * 60000, blocked)) AS due FROM mail_quota");
    if (row?.due === null) return null;
    if (typeof row?.due !== "number") throw new GraphError("unavailable");
    // Coalesce different Retry-After deadlines into a single cleanup per minute.
    return Math.ceil(row.due / 60_000) * 60_000;
  }

  #reserve(mailbox: string) {
    const now = Date.now();
    const minute = Math.floor(now / 60_000);
    let count = 0;
    for (const active of this.#active.values()) {
      if (active.mailbox === mailbox && ++count >= 4) throw new GraphError("throttled", 1);
    }
    this.expire(now);
    const [state] = this.#sql.exec(`SELECT coalesce(sum(requests),0) AS total, coalesce(max(blocked),0) AS untilMs
      FROM mail_quota WHERE mailbox = ?`, mailbox);
    if (typeof state?.total !== "number" || typeof state.untilMs !== "number") throw new GraphError("unavailable");
    if (state.untilMs > now) throw new GraphError("throttled", Math.ceil((state.untilMs - now) / 1000));
    if (state.total >= 10_000) throw new GraphError("throttled", 60);
    this.#sql.exec(`INSERT INTO mail_quota (mailbox,minute,requests) VALUES (?,?,1)
      ON CONFLICT(mailbox,minute) DO UPDATE SET requests=requests+1`, mailbox, minute);
    return minute;
  }

  // Reserve before a write claim. The broker calls start in the same turn or discards it.
  prepareMail<T>(grant: GraphGrant, controller: AbortController,
    start: (throttle: (wait: number) => void) => Promise<T>) {
    const { tid, oid } = grant.identity;
    const mailbox = createHash("sha256").update(JSON.stringify([tid, oid])).digest("base64");
    const minute = this.#reserve(mailbox);
    let used = false;
    return async () => {
      if (used) throw new GraphError("unavailable");
      used = true;
      this.#active.set(controller, { mailbox, lineage: grant.lineage });
      try {
        return await start(wait => {
          this.#sql.exec("UPDATE mail_quota SET blocked=max(blocked,?) WHERE mailbox=? AND minute=?",
            Date.now() + wait, mailbox, minute);
        });
      } finally {
        this.#active.delete(controller);
      }
    };
  }

  async #fetch(grant: GraphGrant, right: string, step: ReadStep, page: { url: string; expiresAt: number },
    signal?: AbortSignal, check?: () => void, workbook?: WorkbookCall, media?: MediaCall, until?: number) {
    const deadline = until ?? workbook?.deadline ?? Date.now() + 12_000;
    for (let attempt = 0; ; attempt++) {
      signal?.throwIfAborted();
      check?.();
      const result = await grant.dispatch(right, bearer => {
        signal?.throwIfAborted();
        const headers = new Headers({ Accept: media?.accept ?? "application/json" });
        if (!media?.anonymous) {
          if (!page.url.startsWith("https://graph.microsoft.com/")) throw new GraphError("provider_error");
          headers.set("Authorization", "Bearer " + bearer);
        }
        // Partial ranges and exact-length media checks apply to the original
        // representation. A coded response still fails the byte reader.
        if (media) headers.set("Accept-Encoding", "identity");
        if (media?.range) headers.set("Range", media.range);
        const { body } = step;
        if (workbook?.session) headers.set("Workbook-Session-Id", workbook.session);
        if (body !== undefined || step.outlookDelta === "calendar" || profileContentType(right)) headers.set("Content-Type", "application/json");
        if (step.mailDeltaPrefer) headers.set("Prefer", step.mailDeltaPrefer);
        if (right === read.id && step.single) headers.set("Prefer", 'outlook.body-content-type="text"');
        const controller = new AbortController();
        const request = new Request(page.url, {
          method: step.method, headers, body, redirect: "manual",
          signal: AbortSignal.any([controller.signal, AbortSignal.timeout(Math.max(1, Math.min(deadline, page.expiresAt) - Date.now())),
            ...(signal ? [signal] : [])]),
        });
        return this.prepareMail(grant, controller, async throttle => {
          signal?.throwIfAborted();
          check?.();
          if (Date.now() >= page.expiresAt) throw new GraphError("invalid_cursor");
          if (Date.now() >= deadline) throw new GraphError("provider_error");
          try {
            const response = await fetch(request);
            if (response.status === 429 || response.status === 503) {
              void response.body?.cancel().catch(() => {});
              const wait = backoff(response.headers.get("Retry-After"), attempt);
              throttle(wait);
              return { wait };
            }
            if (media) return { parsed: await media.parse(response, request.signal, () => {
              grant.recheck();
              check?.();
            }) };
            if (workbook?.status === 204 && response.status === 204 && !response.redirected && !response.body) {
              return { parsed: {} };
            }
            return { parsed: await graphResponse(response, workbook?.status ?? 200, workbook?.calculation) };
          } catch (error) {
            if (Date.now() >= page.expiresAt) throw new GraphError("invalid_cursor");
            if (error instanceof GraphError) throw error;
            throw new GraphError("provider_error");
          }
        });
      });
      check?.();
      if (result.wait === undefined) return result.parsed;
      const retryAt = Date.now() + result.wait;
      if (retryAt >= page.expiresAt) throw new GraphError("invalid_cursor");
      if (until || workbook || attempt >= 2 || result.wait > 2000 || retryAt >= deadline) {
        throw new GraphError("throttled", Math.ceil(result.wait / 1000));
      }
      // A timer may wake just before the shared mailbox block expires.
      for (let delay = retryAt - Date.now(); delay > 0; delay = retryAt - Date.now()) {
        await new Promise(resolve => setTimeout(resolve, delay));
      }
    }
  }

  // Creation is an additional, terminal source only for the exact personal GET.
  // Keep its existing read prerequisites. Never issue as find: that would also
  // authorize the reference for meeting artifacts and changes.
  #meetingRights(grant: GraphGrant) {
    const get = this.#extra.get(meetingGet), find = this.#extra.get(meetingFind);
    const rule = get?.references?.consumes?.meetingId;
    if (!get || !find || get.transport.version !== "v1.0" || get.transport.method !== "GET" ||
        get.transport.operationId !== "me.GetOnlineMeetings" || get.transport.path !== "/me/onlineMeetings/{onlineMeeting-id}" ||
        get.references?.itemKey !== "meetingId" || get.references.produces || rule?.kind !== "meetings.online" ||
        rule.from.length !== 1 || rule.from[0] !== meetingFind) return;
    const create = grant.rights.find(r => r.id === meetingCreate);
    if (create?.effect !== "write" || create.revision !== "1" || typeof create.limits !== "string" ||
        !/^[A-Za-z0-9_-]{43}$/.test(create.limits) || create.scopes.length !== 1 ||
        create.scopes[0] !== "OnlineMeetings.ReadWrite") return;
    const reads = [get.right, find.right];
    if (!reads.every(right => grant.rights.some(r => r.id === right.id && r.effect === "read" &&
        r.revision === right.revision && r.limits === right.limits && r.scopes.length === 1 &&
        r.scopes[0] === "OnlineMeetings.Read" && right.scopes[0] === r.scopes[0]))) return;
    return { producer: { id: create.id, revision: create.revision, limits: create.limits },
      ancestors: reads.map(({ id, revision, limits }) => ({ id, revision, limits })) };
  }

  meetingReferenceGrant(grant: GraphGrant) {
    const rights = this.#meetingRights(grant);
    if (!rights) return;
    return createHash("sha256").update(JSON.stringify([grant.identity.tid, grant.identity.oid, grant.clientId,
      grant.lineage, grant.generation, grant.revision, grant.rev, grant.policyVersion, rights])).digest("base64url");
  }

  async meetingResult(grant: GraphGrant, id: string) {
    const rights = this.#meetingRights(grant);
    if (!rights || typeof id !== "string" || !graphId.test(id)) throw new GraphError("unavailable");
    const stamp = this.meetingReferenceGrant(grant);
    const referenceExpiresAt = Date.now() + ttl;
    const recheck = () => {
      grant.recheck();
      if (!stamp || stamp !== this.meetingReferenceGrant(grant) || Date.now() >= referenceExpiresAt) {
        throw new GraphError("unavailable");
      }
    };
    const row = { id };
    await issueReferences(grant, this.#storeFor(grant), rights.producer, { field: "id", kind: "meetings.online" },
      [], {}, [row], { expiresAt: referenceExpiresAt, recheck, ancestors: rights.ancestors });
    recheck();
    return { id: row.id, referenceExpiresAt };
  }

  #resolve(grant: GraphGrant, consumes: Consumes, args: Record<string, unknown>, readOp?: string) {
    const meeting = readOp === meetingGet && this.#meetingRights(grant);
    const rules = meeting && consumes.meetingId
      ? { ...consumes, meetingId: { ...consumes.meetingId, from: [meetingFind, meetingCreate] } } : consumes;
    return resolveReferences(grant, this.#storeFor(grant), rules, args, issuer => {
      if (issuer.id === meetingCreate) {
        const current = meeting && this.#meetingRights(grant)?.producer;
        return !!current && current.revision === issuer.revision && current.limits === issuer.limits;
      }
      const current = this.#extra.get(issuer.id)?.right;
      return current?.revision === issuer.revision && current.limits === issuer.limits &&
        grant.rights.some(r => r.id === issuer.id && r.effect === "read" && r.revision === issuer.revision &&
          r.limits === issuer.limits && current.scopes.every(scope => r.scopes.includes(scope)));
    });
  }

  resolveMail(grant: GraphGrant, value: unknown, kind: "message" | "conversation" | "folder") {
    return resolveMail(grant, this.#storeFor(grant), value, kind);
  }

  async mailResult(grant: GraphGrant, op: string, id: string, moved?: { parent: string; thread: string }) {
    const row = { id, conversationId: moved?.thread };
    const referenceExpiresAt = Date.now() + ttl;
    await issueMail(grant, this.#storeFor(grant), op, [row], referenceExpiresAt, () => grant.recheck(), moved?.parent);
    return { id: row.id, referenceExpiresAt };
  }

  // Trusted change contracts bind these rules to their own authority and validate
  // the resolved path grammar. Recheck synchronously at the point of dispatch.
  async resolveChange(grant: GraphGrant, consumes: Consumes, args: Record<string, unknown>, ids: readonly string[] = Object.keys(args)) {
    validateConsumers(consumes, ids);
    const proof = await this.#resolve(grant, consumes, args);
    return { args: proof.args, expiresAt: proof.expiresAt, recheck: proof.recheck,
      workbooks: proof.workbooks as ReadonlyMap<string, string>,
      namedRoot: proof.ancestors.some(issuer => issuer.id === namedRoot),
      files: proof.files, business: proof.business, roots: proof.roots as ReadonlyMap<string, string> };
  }

  async read(grant: GraphGrant, op: string, args: unknown, cursor?: string, signal?: AbortSignal,
    outerExpiry = Infinity): Promise<Page> {
    grant.recheck();
    if (outerExpiry !== Infinity && (!Number.isSafeInteger(outerExpiry) || outerExpiry <= Date.now())) {
      throw new GraphError("invalid_cursor");
    }
    const extra = this.#extra.get(op);
    const right = extra?.right ?? read;
    if (!grant.rights.some(r => r.id === right.id && r.effect === "read" && r.revision === right.revision &&
        right.scopes.every(s => r.scopes.includes(s)) && (!extra || r.limits === extra.right.limits))) {
      throw new GraphError("unavailable");
    }
    const selector = !extra && (op === "mail.get" ? "message" : op === "mail.thread" ? "conversation" :
      op === "mail.children" || op === "mail.folderMessages" ? "folder" : undefined);
    const mail = selector ? await this.resolveMail(grant, object(args) ? args.id : undefined, selector) : undefined;
    const refs = extra?.references;
    const input = refs?.parse(args);
    const proof = input && refs?.consumes ? await this.#resolve(grant, refs.consumes, input, op) : undefined;
    if (refs?.rootEvidence && !proof?.business.has("driveId")) throw new GraphError("unavailable");
    const rootStamp = op === namedRoot ? proof?.roots.get("driveItemId") : undefined;
    if (op === namedRoot && (!rootStamp || !proof?.business.has("driveId"))) throw new GraphError("unavailable");
    const resolved = proof?.args ?? input;
    const step = extra ? extra.plan(resolved ?? args, grant.identity) : plan(op, args, mail);
    const namedItem = op === "files.drive.item.get" && proof?.ancestors.some(issuer => issuer.id === namedRoot);
    if (namedItem) step.url.searchParams.set("$select", rootChecks.join(","));
    const pagingKey = "pagingKey" in step ? step.pagingKey : "legacy";
    const deltaRead = "mailDelta" in step && step.mailDelta ? "mail" :
      "outlookDelta" in step && step.outlookDelta ? "outlook" :
      "library" in step && step.library?.history?.delta ? "drive" :
      "ownerFile" in step && step.ownerFile?.action === "delta" ? "drive" :
      "taskData" in step && isTaskDelta(step.taskData) ? "task" : undefined;
    const workbook = "workbook" in step && step.workbook;
    const memberLookup = "memberLookup" in step && step.memberLookup;
    const pageable = !step.single && step.method === "GET" && !workbook && !memberLookup;
    const { tid, oid } = grant.identity;
    const sharing = "sharing" in step ? step.sharing : undefined;
    const shareStamp = sharing ? proof?.sharing.get("driveItemId") : undefined;
    if (sharing && (!shareStamp || !proof?.business.has("driveId"))) throw new GraphError("invalid_arguments");
    const library = "library" in step ? step.library : undefined;
    const tagMember = op === "teams.tagMember" || op === "teams.channelTagMember";
    const channelMember = op === "teams.accessMember" && proof?.channelMembers.get("memberId");
    if (op === "teams.accessMember" && !channelMember) throw new GraphError("invalid_arguments");
    const selectedUser = tagMember && proof?.tagUsers.get("memberId");
    if (tagMember && !selectedUser) throw new GraphError("invalid_arguments");
    const location = library && libraryInput(library, proof);
    // Implicit drive URLs omit the selected drive. Keep the cursor tied
    // to the exact original receipts, including their parent context.
    const owner = "ownerFile" in step && step.ownerFile;
    const binding = JSON.stringify([grant.lineage, grant.generation, grant.revision, grant.rev, grant.policyVersion,
      tid, oid, grant.clientId, right.id, right.revision, extra ? transportRevision : read.revision, op, step.url.href,
      ...(owner && input ? [createHash("sha256").update(JSON.stringify(input)).digest("base64url")] : []),
      ...(extra ? [extra.right.limits] : []), ...(mail ? [mail.parent, mail.thread] : []), ...(proof ? [proof.ancestors] : []), ...(location ? [location.entry ? location : location.location] : [])]);
    const series: string | undefined = cursorLinks(deltaRead).series && cursor === undefined ? crypto.randomUUID() : undefined;
    let page = { url: step.url.href, expiresAt: Infinity, seen: 0, series };
    if (cursor !== undefined) {
      if (!pageable || typeof cursor !== "string" || !cursorPattern.test(cursor)) throw new GraphError("invalid_cursor");
      page = resume(await this.#storeFor(grant).get(grant.lineage, cursor), binding, step.url, pagingKey, deltaRead);
    }
    // A continuation can only shorten a chain. The same deadline applies to
    // every child reference, next/delta cursor and release of the page itself.
    page.expiresAt = Math.min(page.expiresAt, outerExpiry);
    const expiresAt = Math.min(page.expiresAt, proof?.expiresAt ?? Infinity, mail?.expiresAt ?? Infinity, Date.now() + ttl);
    function recheck() {
      signal?.throwIfAborted();
      if (mail) mail.recheck();
      if (proof) proof.recheck();
      else grant.recheck();
      if (Date.now() >= expiresAt) throw new GraphError("invalid_cursor");
    }
    recheck();
    const until = Date.now() + 12_000;
    const sendBoundGet = (url: string, media?: MediaCall) => {
      recheck();
      if (Date.now() >= until) throw new GraphError("provider_error");
      return this.#fetch(grant, right.id, { method: "GET", single: true },
        { url, expiresAt: page.expiresAt }, signal, recheck, undefined, media, until);
    };
    const verifyParent = library?.history ? verifyLibraryHistory(library, resolved ?? {}, tid, location) :
      "verifyParent" in step ? step.verifyParent : undefined;
    const member = "verifyMember" in step ? step.verifyMember : undefined;
    const resource = "resource" in step ? step.resource : undefined;
    const verifyPeer = member && (async () => {
      const digest = proof?.peers.get("userId");
      if (!digest) throw new GraphError("invalid_arguments");
      recheck();
      const row = await this.#fetch(grant, member.authority, { method: "GET", single: true },
        { url: member.url, expiresAt }, signal, recheck, undefined, undefined, until);
      return member.verify(row, digest);
    });
    const mailAddress = verifyPeer ? await verifyPeer() : undefined;
    const verifyResource = resource?.adapter.probe && (async () => {
      const { authority, args } = resource;
      if (!proof?.ancestors.some(issuer => issuer.id === authority)) throw new GraphError("unavailable");
      const get = (url: string) => {
        recheck();
        return this.#fetch(grant, authority, { method: "GET", single: true },
          { url, expiresAt }, signal, recheck, undefined, undefined, until);
      };
      if (!resource.peer) return resource.adapter.probe?.(args, get);
      if (!mailAddress) throw new GraphError("unavailable");
      return resource.adapter.probe?.(args, mailAddress, get);
    });
    const vocabulary = "verifyVocabulary" in step ? step.verifyVocabulary : undefined;
    const checkVocabulary = vocabulary && (() => vocabulary((authority, url) => {
      if (!proof?.ancestors.some(issuer => issuer.id === authority)) throw new GraphError("unavailable");
      recheck();
      return this.#fetch(grant, authority, { method: "GET", single: true },
        { url, expiresAt }, signal, recheck, undefined, undefined, until);
    }));
    const termContext = await checkVocabulary?.();
    const before = verifyResource ? await verifyResource() : undefined;
    if (sharing && !sharing.status && before !== shareStamp) throw new GraphError("unavailable");
    if (verifyParent) await verifyParent(sendBoundGet);
    const guarded = (checkVocabulary || verifyParent || member || verifyResource) && !("binary" in step &&
      (step.binary === "photo" || step.binary === "noteLocationText" || step.binary === "noteLocationResource"));
    const data = guarded ? await sendBoundGet(page.url) : "binary" in step && step.binary ?
      await readMedia(step.binary, step.url, tid, resolved ?? args, proof, sendBoundGet, call => sendBoundGet(call.url, call), oid) :
      owner ? await ownerRequest(owner, page.url, proof, tid, oid, sendBoundGet) :
      workbook ? await readWorkbook(step.url.href, proof, call => {
      recheck();
      if (Date.now() >= call.deadline) throw new GraphError("provider_error");
      return this.#fetch(grant, right.id, { method: call.method, body: call.body, single: true },
        { url: call.url, expiresAt: page.expiresAt }, signal, recheck, call);
    }, tid, "body" in step ? step.body : undefined, extra?.transport.version, extra?.transport.target === "drives") :
      await this.#fetch(grant, right.id, step, page, signal, recheck);
    if (verifyParent) await verifyParent(sendBoundGet);
    if (checkVocabulary && await checkVocabulary() !== termContext) throw new GraphError("unavailable");
    if (verifyResource && await verifyResource() !== before) throw new GraphError("unavailable");
    if (verifyPeer) await verifyPeer();
    recheck();
    if (resource && !resource.peer && "check" in resource.adapter) resource.adapter.check(data, resource.args);
    if (resource?.peer) {
      if (!mailAddress) throw new GraphError("unavailable");
      resource.adapter.check?.(data, resource.args, mailAddress);
    }
    if (sharing && sharing.status && sharingStamp(data, tid, oid, resolved?.driveId) !== shareStamp) {
      throw new GraphError("unavailable");
    }
    if (namedItem && proof) checkNamedFile(data, tid, proof.args, proof.files.get("driveItemId"));
    const rows = step.single ? [data] : data.value;
    const link = data["@odata.nextLink"];
    const deltaLink = data["@odata.deltaLink"];
    if (deltaRead ? (deltaLink === undefined) === (link === undefined) : deltaLink !== undefined) {
      throw new GraphError("provider_error");
    }
    const readDelta = cursorLinks(deltaRead).delta;
    const delta = deltaLink === undefined ? undefined : readDelta(deltaLink, step.url, "provider_error");
    if ("skipTop" in step && step.skipTop && Array.isArray(rows) && rows.length > step.size) throw new GraphError("too_large");
    if (!Array.isArray(rows) || rows.length > step.size || (!pageable && link !== undefined)) {
      throw new GraphError("provider_error");
    }
    const readNext = cursorLinks(deltaRead).next;
    const next = link === undefined ? undefined : readNext(link, step.url, "provider_error", pagingKey);
    if (next === page.url) throw new GraphError("provider_error");
    const seen = page.seen + rows.length;
    const capped = op === "mail.search" && seen >= 1000;
    const selected = "constrain" in step ? step.constrain(rows) : rows;
    if (channelMember && accessMember(data) !== channelMember) throw new GraphError("provider_error");
    if (selectedUser && tagUser(data, tid) !== selectedUser) throw new GraphError("provider_error");
    const libraries = library && (library.history ? historyReceipts : libraryReceipts)(library, selected, resolved ?? {}, tid, location);
    const result: Page = { items: selected.map(row => step.project(row, page.series)), complete: link === undefined && !capped };
    if (input && refs?.itemKey && refs.consumes?.[refs.itemKey]) {
      const key = refs.itemKey;
      if (refs.produces?.field !== "id") for (const item of result.items) item.id = input[key];
    }
    if (!extra && result.items.length) {
      const parent = op === "mail.children" || op === "mail.folderMessages" ? mail?.id : op === "mail.get" ? mail?.parent : undefined;
      await issueMail(grant, this.#storeFor(grant), op, result.items, expiresAt, recheck, parent);
    }
    if (extra && resolved && refs?.produces) {
      recheck();
      const noteTarget = op === "onenote.groups.pages" ? "onenote.groups." : op === "onenote.sites.pages" ? "onenote.sites." : undefined;
      const recordPage = noteTarget && grant.rights.some(r => r.id === noteTarget + "text" || r.id === noteTarget + "resource");
      await issueReferences(grant, this.#storeFor(grant), extra.right, refs.produces, refs.parents, resolved,
        result.items, { expiresAt, recheck, ancestors: proof?.ancestors ?? [] }, selected.map((row, index) => ({
          sharing: owner && owner.action === "roles" ? proof?.sharing.get("driveItemId") : sharing?.status ? shareStamp :
            refs.fileEvidence && op !== namedRoot && this.#extra.has("files.sharing.status") && proof?.business.has("driveId") ?
              sharingStamp(row, tid, oid, resolved.driveId, { folder: resolved.driveItemId }) : undefined,
          channelMember: op === "teams.accessMembers" ? accessMember(row) : undefined,
          notePage: recordPage ? locationPageStamp(row) : undefined,
          tagUser: op === "teams.tagMembers" || op === "teams.channelTagMembers" ? tagUser(row, tid) : undefined,
          ...libraries?.[index],
          root: refs.rootEvidence ? rootEvidence(row, tid, String(resolved.driveId)) : undefined,
          peer: memberLookup ? memberDigest(row, grant.identity) : undefined,
          workbook: refs.workbookEvidence || op === namedRoot ? workbookDigest(row) : workbook ? proof?.workbooks.get("driveItemId") : undefined,
          business: refs.ownDrive && object(row) && row.driveType === "business" ? true : undefined,
          ...op === namedRoot ? namedFile(row, tid, resolved, rootStamp) :
            refs.fileEvidence && proof?.business.has("driveId") && typeof resolved.driveId === "string" &&
            listedEvidence(row, tid, resolved.driveId, op === "files.drive.item.children.list" ?
              { id: resolved.driveItemId, digest: proof.directories.get("driveItemId") } : undefined),
        })));
      recheck();
    }
    const json = JSON.stringify(result);
    if (encoder.encode(json + JSON.stringify(json)).length > 31_500) throw new GraphError("too_large");
    if ((next || delta) && !capped) {
      const record = JSON.stringify({ binding, next, delta, expiresAt, seen, series: page.series });
      if (encoder.encode(record).length > 16_384) throw new GraphError("too_large");
      recheck();
      const token = await this.#storeFor(grant).put(grant.lineage, record, expiresAt, recheck);
      recheck();
      if (!cursorPattern.test(token)) throw new GraphError("provider_error");
      if (delta) result.deltaCursor = token;
      else result.cursor = token;
    }
    deadlines.set(result, expiresAt);
    recheck();
    return result;
  }
}
