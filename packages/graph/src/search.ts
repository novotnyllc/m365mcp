import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { reachable, type Right } from "@m365mcp/broker/src/grants.ts";
import { isReadContract, type ReadContract } from "./contracts.ts";
import { GraphError, object, operations, rights } from "./mail.ts";
import { candidateGuidance, candidates } from "./search-candidates.ts";
import { referencePattern } from "./references.ts";
import { mailItemKey, pageExpiry, type CursorStore, type GraphGrant, type MailReader, type Page } from "./transport.ts";

// Search composes existing typed reads. Only these columns participate in local
// matches. Adding a read to the registry alone never adds a search source.
// A new source revision requires reviewing its target and projection here.
const columns = [
  ["calendar.groups.list", "1", "name"],
  ["calendar.personal.calendars", "1", "name"],
  ["calendar.personal.events", "1", "subject"],
  ["calendar.personal.namedEvents", "1", "subject"],
  ["calendar.personal.view", "1", "subject"],
  ["calendar.personal.namedView", "1", "subject"],
  ["calendar.personal.instances", "1", "subject"],
  ["calendar.personal.namedInstances", "1", "subject"],
  ["excel.worksheets.list", "2", "name"],
  ["excel.tables.list", "1", "name"],
  ["files.drives.list", "1", "name"],
  ["files.drive.root.children.list", "1", "name"],
  ["files.drive.item.children.list", "1", "name"],
  ["mail.notes.list", "2", "subject"],
  ["mail.categories.list", "2", "displayName"],
  ["mail.rules.list", "2", "displayName"],
  ["mail.attachments.list", "2", "name"],
  ["mail.attachments.inFolder", "2", "name"],
  ["mail.folders.messages", "1", "subject"],
  ["mail.folders.targets", "1", "displayName"],
  ["mail.folders.childTargets", "2", "displayName"],
  ["mail.messages.targets", "1", "subject"],
  ["meetings.online.get", "2", "subject"],
  ["onenote.notebooks", "1", "displayName"],
  ["onenote.notebookGroups", "1", "displayName"],
  ["onenote.childGroups", "1", "displayName"],
  ["onenote.notebookSections", "1", "displayName"],
  ["onenote.groupSections", "1", "displayName"],
  ["onenote.pages", "1", "title"],
  ["onenote.sharedNotebooks", "1", "displayName"],
  ["onenote.sharedNotebookGroups", "1", "displayName"],
  ["onenote.sharedChildGroups", "1", "displayName"],
  ["onenote.sharedNotebookSections", "1", "displayName"],
  ["onenote.sharedGroupSections", "1", "displayName"],
  ["onenote.sharedPages", "1", "title"],
  ["people.contacts.list", "1", "displayName"],
  ["people.contacts.folders", "1", "displayName"],
  ["people.contacts.inFolder", "1", "displayName"],
  ["people.lists.list", "1", "displayName"],
  ["sharepoint.sites.followed", "1", "displayName"],
  ["sharepoint.sites.children", "1", "displayName"],
  ["sharepoint.lists.list", "1", "name"],
  ["sharepoint.pages.list", "1", "title"],
  ["sharepoint.pages.articles", "1", "title"],
  ["sharepoint.pages.newsLinks", "1", "title"],
  ["sharepoint.pages.templates", "1", "title"],
  ["sharepoint.columns.site", "1", "name"],
  ["sharepoint.columns.list", "1", "name"],
  ["sharepoint.types.site", "1", "name"],
  ["sharepoint.types.list", "1", "name"],
  ["sharepoint.columns.siteType", "1", "name"],
  ["sharepoint.columns.listType", "1", "name"],
  ["sharepoint.taxonomy.groups", "1", "displayName"],
  ["tasks.todo.lists", "1", "displayName"],
  ["tasks.todo.tasks", "1", "title"],
  ["tasks.todo.references", "2", "displayName"],
  ["tasks.todo.attachments", "2", "name"],
  ["tasks.planner.assigned", "1", "title"],
  ["tasks.planner.myDay", "1", "title"],
  ["tasks.planner.plans", "1", "title"],
  ["tasks.planner.buckets", "1", "name"],
  ["tasks.planner.planTasks", "1", "title"],
  ["tasks.planner.bucketTasks", "1", "title"],
  ["teams.primaryChannel", "1", "displayName"],
  ["teams.channelMembers", "1", "displayName"],
] as const;

const revision = "1";
const cursor = z.string().regex(/^[A-Za-z0-9_-]{22,128}$/);
const source = z.strictObject({
  op: z.string().min(1).max(128),
  args: z.record(z.string().regex(/^[a-zA-Z][a-zA-Z0-9_]*$/), z.string().max(514)).optional(),
  cursor: cursor.optional(),
});
// Share the native grammar without planning a mail read for a scan-only grant.
const mail = operations.find(o => o.op === "mail.search");
const properties = mail?.args.properties;
const nativeQuery = object(properties) && object(properties.query) ? properties.query : {};
if (typeof nativeQuery.pattern !== "string" || nativeQuery.maxLength !== 128) throw Error("Invalid search grammar");
const request = z.strictObject({
  query: z.string().min(1).max(256).regex(new RegExp(nativeQuery.pattern, "u"))
    .refine(text => Array.from(text).length <= 128).meta({ maxLength: 128 }),
  limit: z.int().min(1).max(5),
  sources: z.array(source).min(1).max(4),
});
const continuation = z.strictObject({
  type: z.literal("search-v1"), binding: z.string(), cursor, expiresAt: z.int(),
});
const ttl = 600_000;

type Source = {
  op: string;
  topic: string;
  right: Right;
  field: string;
  mode: "native" | "scan" | "single";
  contract?: ReadContract;
  queryArg?: "query" | "q";
  output?: "title" | "reference";
};

type Authority = Pick<GraphGrant, "rights" | "recheck">;
function available(grant: Authority, registered: readonly ReadContract[], candidate: boolean) {
  grant.recheck();
  const contracts = new Map<string, ReadContract>();
  for (const contract of registered) {
    if (!isReadContract(contract) || contracts.has(contract.right.id) || contract.right.id === rights[0].id ||
      operations.some(o => o.op === contract.right.id)) throw new GraphError("unavailable");
    contracts.set(contract.right.id, contract);
  }
  const selected = new Map(grant.rights.map(right => [right.id, right]));
  if (selected.size !== grant.rights.length) throw new GraphError("unavailable");
  const catalog: Right[] = [rights[0], ...registered.map(c => c.right)];
  const active = reachable(catalog.filter(right => {
    // Cross-source search still requires a listing. An exact root lookup is direct access only.
    if (right.id === "files.drive.root.byName.get") return false;
    const saved = selected.get(right.id);
    return saved?.effect === "read" && saved.revision === right.revision && saved.limits === right.limits &&
      !("mode" in saved && saved.mode !== undefined) && saved.scopes.length === right.scopes.length &&
      right.scopes.every(scope => saved.scopes.includes(scope));
  }), "selected");
  const enabled = new Set(active.map(right => right.id));
  const sources = new Map<string, Source>();
  if (mail && rights[0].revision === "2" && enabled.has(mail.right)) {
    sources.set(mail.op, { op: mail.op, topic: mail.topic, field: "subject", right: rights[0], mode: "native" });
  }
  for (const [op, expectedRevision, field] of columns) {
    const contract = contracts.get(op);
    if (!contract || !enabled.has(op) || contract.right.revision !== expectedRevision ||
        contract.transport.method !== "GET") continue;
    const mode = contract.transport.paging === "single" ? "single" : "scan";
    sources.set(op, { op, mode, field, contract, right: contract.right, topic: contract.operation.topic });
  }
  if (candidate) for (const spec of candidates) {
    const contract = contracts.get(spec.op);
    if (!contract || !enabled.has(spec.op) || contract.right.revision !== spec.revision ||
        contract.transport.method !== "GET" || contract.transport.paging !== "page") continue;
    const queryArg = "queryArg" in spec ? spec.queryArg : undefined;
    sources.set(spec.op, { op: spec.op, mode: queryArg ? "native" : "scan", field: spec.field,
      output: spec.output, queryArg, contract, right: contract.right, topic: contract.operation.topic });
  }
  return { sources, active };
}

// Use the topic for display only. There is no independent search grant or JS
// capability. Discovery must use the same runtime registration as execution.
export function searchOperation(grant: Authority, registered: readonly ReadContract[]) {
  return describe(grant, registered, false);
}

function describe(grant: Authority, registered: readonly ReadContract[], candidate: boolean) {
  const { sources } = available(grant, registered, candidate);
  const first = sources.values().next().value;
  if (!first) return;
  const { limit: _limit, query: _query, q: _q, ...args } = first.contract?.operation.example ?? {};
  const selected = [...sources.values()];
  const id = selected.some(source => source.output === "title") ? "id?" : "id";
  const result = "{items:{op:string," + id + ":string,title:string,truncated:boolean,match:string}[]," +
    "coverage:{op:string,mode:string,field:string,limit:number,continued:boolean,status:string,cursor?:string,error?:string}[],complete:boolean}";
  const schema = z.toJSONSchema(request);
  return {
    op: "search.permitted", revision, effect: "read", topic: first.topic,
    label: { en: "Search selected sources", es: "Buscar en fuentes seleccionadas", ja: "選択した情報源を検索" },
    terms: "search across sources buscar en varias fuentes 横断検索",
    signature: "search.permitted(query:string,limit:number,sources:{op:string,args?:object,cursor?:string}[]) -> " + result,
    description: "Select 1–4 distinct reads. Supply their usual arguments except " +
      (sources.has("files.drive.root.search") ? "q, query and limit. " : "query and limit. ") +
      "Use 1–128 letters, digits, marks, spaces or .@_- with at least one letter or digit. " +
      "Each operation covers one target. Request 1–5 rows per source on one page. " +
      (selected.some(s => s.mode === "single") ? "Single reads check just the specified item. " : "") +
      (selected.some(s => s.mode !== "native") ?
        "Local matches use literal text in the listed field after NFKC normalization and lowercasing, without following links or inspecting nested content. " : "") +
      "Repeat the same query, limit and source args with that source’s cursor. " +
      "Check each status (end, more, partial or failed). Skipped sources also make complete false." +
      (candidate ? candidateGuidance(sources) : "") +
      (sources.has("mail.search") ? " Native mail matches sender, subject or body up to 1,000 results. Use the returned reference for mail.get." : "") +
      ([...sources.keys()].some(op => op.startsWith("excel.")) ?
        " Excel scans match names inside the selected workbook, open temporary unsaved sessions and cannot page. A full page is partial." : ""),
    args: schema, result,
    sources: selected.map(({ op, mode, field }) => ({ op, mode, field })),
    example: { query: "project", limit: 3, sources: [{ op: first.op, args }] },
  } as const;
}

export type SearchOperation = NonNullable<ReturnType<typeof searchOperation>>;

function prepare(raw: unknown, available: Map<string, Source>) {
  const parsed = request.safeParse(raw);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  const { query, limit, sources } = parsed.data;
  const seen = new Set<string>();
  const reads = sources.flatMap(({ op, args = {}, cursor }) => {
    const entry = available.get(op);
    if (!entry) return [];
    if (seen.has(op) || Object.hasOwn(args, "limit") || Object.hasOwn(args, "query") ||
        (entry.queryArg === "q" && Object.hasOwn(args, "q"))) {
      throw new GraphError("invalid_arguments");
    }
    seen.add(op);
    const input = entry.mode === "single" ? args : entry.queryArg ?
      { ...args, [entry.queryArg]: query, limit } : { ...args, limit };
    if (entry.contract) {
      // Validate external references as handles. Only MailReader resolves them.
      if (entry.contract.references) entry.contract.references.parse(input);
      else entry.contract.plan(input);
    } else if (Object.keys(args).length) throw new GraphError("invalid_arguments");
    return [{ entry, cursor, input: entry.contract ? input : { query, limit } }];
  });
  if (!reads.length) throw new GraphError("unavailable");
  return { query, limit, reads, allSelected: reads.length === sources.length };
}

// The underlying Graph cursor binds the request URL. A local scan also needs
// to bind its search term and the caller's exact protected arguments.
function binding(grant: GraphGrant, entry: Source, query: string, limit: number, input: object, candidate: boolean) {
  return createHash("sha256").update(JSON.stringify([
    candidate ? "candidate-" + revision : revision, grant.identity.tid, grant.identity.oid, grant.clientId, grant.lineage, grant.generation,
    grant.revision, grant.rev, grant.policyVersion, entry.op, entry.right.revision, entry.right.limits,
    entry.mode, entry.field, query, limit, Object.entries(input).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0),
  ])).digest("base64url");
}

function resume(raw: string | undefined, binding: string) {
  try {
    const record = continuation.parse(raw && parseUniqueJSON(raw));
    if (record.binding === binding && record.expiresAt > Date.now() && record.expiresAt <= Date.now() + ttl) {
      return record;
    }
  } catch {
    // Do not reveal parsing errors, stale records or provider cursors.
  }
  throw new GraphError("invalid_cursor");
}

const ranks = { exact: 0, prefix: 1, contains: 2, native: 3 };
type Hit = { op: string; id?: string; title: string; truncated: boolean; match: keyof typeof ranks };
type Coverage = {
  op: string; mode: Source["mode"]; field: string; limit: number; continued: boolean;
  status: "end" | "more" | "partial" | "failed"; cursor?: string; error?: GraphError["code"];
};

function fold(value: string) {
  return value.normalize("NFKC").toLowerCase();
}

function rank(entry: Source, item: Record<string, unknown>, term: string): Hit | undefined {
  const text = item[entry.field] ?? "";
  if (typeof text !== "string") throw new GraphError("provider_error");
  const title = fold(text);
  const match = title === term ? "exact" : title.startsWith(term) ? "prefix" : title.includes(term) ? "contains" : "native";
  if (match === "native" && entry.mode !== "native") return;
  const prefix = Array.from(text).slice(0, 96).join("");
  return { op: entry.op, title: prefix, truncated: prefix.length !== text.length, match };
}

function matches(entry: Source, page: Page, term: string) {
  // Repeated native mail hits have independent random references. The transport
  // gives those rows a common private key, scoped to this grant and page.
  const hits = new Map<string, Hit & { id: string }>();
  for (const item of page.items) {
    const id = item.id;
    if (typeof id !== "string") throw new GraphError("provider_error");
    const key = entry.contract ? id : mailItemKey(item);
    if (!key || ((entry.mode === "native" || entry.output === "reference") && !referencePattern.test(id))) {
      throw new GraphError("provider_error");
    }
    const hit = rank(entry, item, term);
    if (!hit) continue;
    const prior = hits.get(key);
    if (prior && ranks[prior.match] <= ranks[hit.match]) continue;
    hits.set(key, { op: hit.op, id, title: hit.title, truncated: hit.truncated, match: hit.match });
  }
  return [...hits.values()];
}

function candidateMatches(entry: Source, page: Page, term: string): Hit[] {
  if (entry.output !== "title") return matches(entry, page, term);
  // Equal names can refer to different items. Keep both rows and never
  // invent an ID or copy a field omitted from the reviewed projection.
  return page.items.flatMap(item => rank(entry, item, term) ?? []);
}

export function search(grant: GraphGrant, reader: Pick<MailReader, "read">, registered: readonly ReadContract[],
  store: CursorStore, args: unknown, signal?: AbortSignal) {
  return execute(false, matches, grant, reader, registered, store, args, signal);
}

// Deliberately separate from the application entry points. A request cannot
// opt in, and candidate continuations cannot be replayed on the release path.
export const searchCandidate = Object.freeze({
  operation(grant: Authority, registered: readonly ReadContract[]) {
    const operation = describe(grant, registered, true);
    return operation && { ...operation, candidate: true as const };
  },
  run(grant: GraphGrant, reader: Pick<MailReader, "read">, registered: readonly ReadContract[],
    store: CursorStore, args: unknown, signal?: AbortSignal) {
    return execute(true, candidateMatches, grant, reader, registered, store, args, signal);
  },
});

async function execute<T extends Hit>(candidate: boolean, project: (entry: Source, page: Page, term: string) => T[],
  grant: GraphGrant, reader: Pick<MailReader, "read">,
  registered: readonly ReadContract[], store: CursorStore, args: unknown, signal?: AbortSignal) {
  function check() {
    signal?.throwIfAborted();
    grant.recheck();
  }
  check();
  const { sources, active } = available(grant, registered, candidate);
  const { query, limit, reads, allSelected } = prepare(args, sources);
  const term = fold(query);
  const items: T[] = [];
  const coverage: Coverage[] = [];
  const deadlines = new Map<string, number>();
  for (const { entry, cursor: prior, input } of reads) {
    check();
    const { op, mode, field } = entry;
    const info = { op, field, mode, limit: mode === "single" ? 1 : limit, continued: !!prior };
    const key = binding(grant, entry, query, limit, input, candidate);
    let expiresAt = Infinity;
    function current() {
      check();
      if (Date.now() >= expiresAt) throw new GraphError("invalid_cursor");
    }
    try {
      const next = prior ? resume(await store.get(grant.lineage, prior), key) : undefined;
      expiresAt = next?.expiresAt ?? Infinity;
      const scoped: GraphGrant = {
        ...grant, rights: active, recheck: current,
        dispatch(id, prepare) {
          current();
          return grant.dispatch(id, bearer => {
            current();
            const start = prepare(bearer);
            return () => {
              // Renewal and the broker's final check can consume the remaining lifetime.
              if (Date.now() >= expiresAt) throw new GraphError("invalid_cursor");
              return start();
            };
          });
        },
      };
      current();
      const page = await reader.read(scoped, op, input, next?.cursor, signal, expiresAt);
      expiresAt = Math.min(expiresAt, pageExpiry(page));
      current();
      if (page.items.length > info.limit) throw new GraphError("too_large");
      const hits = project(entry, page, term);
      if (page.cursor) {
        expiresAt = Math.min(expiresAt, Date.now() + ttl);
        current();
        const value = JSON.stringify({ type: "search-v1", binding: key, cursor: page.cursor, expiresAt });
        const token = await store.put(grant.lineage, value, expiresAt, current);
        current();
        if (!cursor.safeParse(token).success) throw new GraphError("provider_error");
        coverage.push({ ...info, status: "more", cursor: token });
      } else {
        // Non-paging workbook sessions cannot prove exhaustion at the row cap.
        const capped = op.startsWith("excel.") && page.items.length === limit;
        coverage.push({ ...info, status: page.complete && !capped ? "end" : "partial" });
      }
      deadlines.set(op, expiresAt);
      items.push(...hits);
    } catch (error) {
      check();
      if (!(error instanceof GraphError) || error.code === "unavailable") throw error;
      coverage.push({ ...info, status: "failed", error: Date.now() >= expiresAt ? "invalid_cursor" : error.code });
    }
  }
  check();
  items.sort((a, b) => ranks[a.match] - ranks[b.match]);
  const result = { items, coverage, complete: allSelected && coverage.every(c => c.status === "end") };
  if (Buffer.byteLength(JSON.stringify(JSON.stringify(result))) > 31_500) throw new GraphError("too_large");
  // A later source can outlast an earlier page. Keep its siblings independent.
  check();
  const now = Date.now();
  for (const row of coverage) {
    if (now < (deadlines.get(row.op) ?? Infinity)) continue;
    result.complete = false;
    result.items = result.items.filter(hit => hit.op !== row.op);
    delete row.cursor;
    row.status = "failed";
    row.error = "invalid_cursor";
  }
  return result;
}
