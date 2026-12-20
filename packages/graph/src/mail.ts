import { referencePattern } from "./reference-format.ts";

export const baseScopes = ["User.Read"] as const;
const read = {
  id: "mail.read",
  revision: "2",
  effect: "read",
  label: "Read mail",
  description: "List folders, search messages and read message text in your own mailbox.",
  scopes: ["Mail.Read"],
} as const;
export const rights = [read] as const;
export const delegatedScopes: readonly string[] = [...new Set([...baseScopes, ...rights.flatMap(r => r.scopes)])];

export class GraphError extends Error {
  readonly code: "invalid_arguments" | "unavailable" | "invalid_cursor" | "throttled" | "provider_error" | "too_large";
  readonly retryAfterSeconds?: number;
  constructor(code: GraphError["code"], retryAfterSeconds?: number) {
    super(code);
    this.code = code;
    this.retryAfterSeconds = retryAfterSeconds;
  }
}

function route(path: string, operationId: string) {
  return { version: "v1.0", method: "GET", path, operationId } as const;
}

const messages = route("/me/messages", "me.ListMessages");
export const detail = route("/me/messages/{message-id}", "me.GetMessages");
const root = route("/me/mailFolders", "me.ListMailFolders");
const children = route("/me/mailFolders/{mailFolder-id}/childFolders", "me.mailFolders.ListChildFolders");
const folder = route("/me/mailFolders/{mailFolder-id}/messages", "me.mailFolders.ListMessages");
export const routes = [messages, detail, root, children, folder] as const;

export const id = /^[A-Za-z0-9_-]{1,512}={0,2}$/;
export const conversation = /^[A-Za-z0-9_+/-]{1,512}={0,2}$/;
const query = /^(?=.*[\p{L}\p{N}])[\p{L}\p{M}\p{N} .@_-]+$/u;
const limit = { type: "integer", minimum: 1, maximum: 10, default: 5 } as const;
const search = { type: "string", minLength: 1, maxLength: 128, pattern: query.source, description: "Search words in sender, subject or body. Outlook returns at most 1,000 matches." } as const;
const messageId = { type: "string", pattern: referencePattern.source, description: "Temporary message reference from a mail result." } as const;
const threadId = { type: "string", pattern: referencePattern.source, description: "Temporary conversationId reference from a message summary." } as const;
const folderId = { type: "string", pattern: referencePattern.source, description: "Temporary folder reference from mail.folders or mail.children." } as const;

type Label = Record<"en" | "es" | "ja", string>;
type Entry = {
  op: string;
  route: typeof routes[number];
  input: { id?: typeof messageId | typeof threadId | typeof folderId; query?: typeof search; limit?: typeof limit };
  label: Label;
};

// Revision 2 is a closed set. Additional capabilities need a separate opt-in.
const catalog: readonly Entry[] = [
  { op: "mail.search", route: messages, input: { query: search, limit },
    label: { en: "Search messages", es: "Buscar mensajes", ja: "メールを検索" } },
  { op: "mail.get", route: detail, input: { id: messageId },
    label: { en: "Read message text", es: "Leer el texto del mensaje", ja: "メール本文を読む" } },
  { op: "mail.unread", route: messages, input: { limit },
    label: { en: "List unread messages", es: "Ver mensajes sin leer", ja: "未読メールを一覧表示" } },
  { op: "mail.thread", route: messages, input: { id: threadId, limit },
    label: { en: "List conversation messages", es: "Ver el hilo de conversación", ja: "スレッドのメールを一覧表示" } },
  { op: "mail.list", route: messages, input: { limit },
    label: { en: "List messages", es: "Ver mensajes", ja: "メールを一覧表示" } },
  { op: "mail.folders", route: root, input: { limit },
    label: { en: "List top-level folders", es: "Ver carpetas principales", ja: "最上位のフォルダーを一覧表示" } },
  { op: "mail.children", route: children, input: { id: folderId, limit },
    label: { en: "List child folders", es: "Ver subcarpetas", ja: "サブフォルダーを一覧表示" } },
  { op: "mail.folderMessages", route: folder, input: { id: folderId, limit },
    label: { en: "List messages in a folder", es: "Ver mensajes de una carpeta", ja: "フォルダー内のメールを一覧表示" } },
];

export type Operation = {
  op: string;
  right: string;
  topic: string;
  effect: "read";
  label: Label;
  signature: string;
  args: Record<string, unknown>;
  result: string;
  js: string;
  source: string;
};

export function object(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
}

function text(value: unknown, pattern?: RegExp) {
  if (typeof value !== "string" || !value.isWellFormed() || (pattern && !pattern.test(value))) {
    throw new GraphError("provider_error");
  }
  return value;
}

function count(value: unknown) {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0) throw new GraphError("provider_error");
  return value;
}

function sender(value: unknown) {
  if (value === null) return null;
  if (!object(value) || !object(value.emailAddress)) throw new GraphError("provider_error");
  return text(value.emailAddress.address);
}

function body(value: unknown) {
  if (!object(value) || value.contentType !== "text") throw new GraphError("provider_error");
  const content = text(value.content);
  const prefix = content.slice(0, 4096).replace(/[\uD800-\uDBFF]$/, "");
  return { body: prefix, truncated: prefix.length < content.length };
}

const summary = {
  id: ["string", (value: unknown) => text(value, id)],
  conversationId: ["string", (value: unknown) => text(value, conversation)],
  subject: ["string|null", (value: unknown) => value === null ? null : text(value)],
  from: ["string|null", sender],
  receivedDateTime: ["string", (value: unknown) => text(value, /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/)],
  isRead: ["boolean", (value: unknown) => {
    if (typeof value !== "boolean") throw new GraphError("provider_error");
    return value;
  }],
} as const;
const folders = {
  id: summary.id, displayName: ["string", (value: unknown) => text(value)],
  childFolderCount: ["number", count], unreadItemCount: ["number", count],
} as const;

function isFolderList(entry: Entry) {
  return entry.route === root || entry.route === children;
}

export const operations: readonly Operation[] = catalog.map(entry => {
  const { op, input, label } = entry;
  const fields = Object.entries(input);
  const required = fields.filter(([, f]) => f.type !== "integer").map(([key]) => key);
  const params = fields.map(([key, f]) => f.type === "integer" ? `${key}?:number` : `${key}:string`).join(",");
  const columns = Object.entries(isFolderList(entry) ? folders : summary);
  const item = columns.map(([name, [type]]) => `${name}:${type}`).join(",") +
    (entry.route === detail ? ",body:string,truncated:boolean" : "");
  const result = `{items:{${item}}[],complete:boolean${input.limit ? ",cursor?:string" : ""}}`;
  return {
    op, right: read.id, topic: isFolderList(entry) || entry.route === folder ? "mail.folders" : "mail.messages",
    effect: read.effect, label, source: "Outlook",
    args: { type: "object", properties: input, required, additionalProperties: false },
    signature: `${op}(${params}) -> ${result}`,
    result, js: `"${op}"(args:{${params}}${input.limit ? ",cursor?:string" : ""}):Promise<${result}>`,
  };
});

// Only MailReader supplies the provider selector after opening a sealed reference.
export function plan(op: string, args: unknown, proof?: { id: string; parent?: string; thread?: string }) {
  const entry = catalog.find(candidate => candidate.op === op);
  if (!entry) throw new GraphError("unavailable");
  const { route, input } = entry;
  if (!object(args) || Object.keys(args).some(key => !Object.hasOwn(input, key))) throw new GraphError("invalid_arguments");
  const target = proof?.id;
  const term = args.query;
  const size = Object.hasOwn(args, "limit") ? args.limit : limit.default;
  if ((input.id && (typeof args.id !== "string" || !referencePattern.test(args.id) || typeof target !== "string" || !(input.id === threadId ? conversation : id).test(target))) ||
    (input.query && (typeof term !== "string" || term.length > search.maxLength * 2 ||
      Array.from(term).length > search.maxLength || !query.test(term))) ||
    typeof size !== "number" || !Number.isInteger(size) || size < limit.minimum || size > limit.maximum) {
    throw new GraphError("invalid_arguments");
  }

  const path = route.path.replace(/\{[^}]+\}/, typeof target === "string" ? encodeURIComponent(target) : "");
  const url = new URL(`https://graph.microsoft.com/${route.version}${path}`);
  const fields = isFolderList(entry) ? folders : summary;
  const selected = Object.keys(fields);
  if (route === detail) selected.push("body");
  const parent = route === children || route === folder ? target : route === detail ? proof?.parent : undefined;
  if (parent) selected.push("parentFolderId");
  url.searchParams.set("$select", selected.join(","));
  if (input.limit) url.searchParams.set("$top", String(size));
  if (op === "mail.search") url.searchParams.set("$search", `"${term}"`);
  if (op === "mail.unread") url.searchParams.set("$filter", "isRead eq false");
  if (op === "mail.thread") url.searchParams.set("$filter", `conversationId eq '${target}'`);

  url.search = url.search.replaceAll("+", "%20");

  function project(value: unknown): Record<string, unknown> {
    if (!object(value)) throw new GraphError("provider_error");
    const item: Record<string, unknown> = {};
    for (const [key, [, parse]] of Object.entries(fields)) item[key] = parse(value[key]);
    if ((parent && value.parentFolderId !== parent) ||
        (route === detail && (item.id !== target || (proof?.thread && item.conversationId !== proof.thread))) || (op === "mail.thread" && item.conversationId !== target) ||
        (op === "mail.unread" && item.isRead !== false)) throw new GraphError("provider_error");
    return route === detail ? { ...item, ...body(value.body) } : item;
  }

  return { url, method: route.method, single: route === detail, size, project };
}
