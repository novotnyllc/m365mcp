import { readFileSync } from "node:fs";
import { z } from "zod";
import { cost } from "./analysis-cost.ts";
import type { Config } from "./config.ts";
import { decode, digest, encode } from "./crypto/tokens.ts";
import { HttpError } from "./http/request.ts";

const entry = z.strictObject({
  area: z.string(),
  effect: z.enum(["read", "write", "send", "shared-send"]),
  withheld: z.enum(["mutable", "handoff", "compound", "text", "lookup"]).optional(),
  required: z.array(z.string()).optional(),
  optional: z.array(z.string()).optional(),
  description: z.string().optional(),
  projection: z.enum(["mail", "calendar"]).optional(),
  approval: z.literal(true).optional(),
});
const raw = readFileSync(new URL("../../infra/m365-effects.json", import.meta.url), "utf8");
const manifest = z
  .strictObject({
    image: z.hex().length(64),
    descriptors: z.hex().length(64),
    reasons: z.record(z.string(), z.string()),
    operations: z.record(z.string(), entry),
  })
  .parse(JSON.parse(raw));
export const revision = "v1." + digest(raw).slice(0, 22);
export const listenerDigest = manifest.image;

const safeName = z
  .string()
  .min(1)
  .max(100)
  .regex(/^[\p{L}\p{M}\p{N}][\p{L}\p{M}\p{N} ._-]*$/u);
const creates = new Map<string, z.ZodType>([
  [
    "send-mail",
    z.strictObject({
      to: z.email().max(254),
      subject: z
        .string()
        .min(1)
        .max(200)
        .regex(/^(?=.*\S)[^\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]+$/u),
      // Permit line breaks but exclude all other control characters from approval text.
      text: z
        .string()
        .min(1)
        .max(4096)
        // oxlint-disable-next-line no-control-regex
        .regex(/^(?=[\s\S]*\S)[^\x00-\x09\x0b-\x1f\x7f-\x9f\p{Cf}\p{Cs}]+$/u),
    }),
  ],
  ["create-calendar", z.strictObject({ name: safeName })],
  ["create-todo-task-list", z.strictObject({ displayName: safeName })],
]);
const identifier = z
  .string()
  .min(1)
  .max(512)
  .regex(/^[a-zA-Z0-9_@!,+=:-][a-zA-Z0-9_@!,+=:.-]*$/);
const keywords = z
  .string()
  .min(1)
  .max(128)
  .regex(/^[\p{L}\p{N} _.-]+$/u);
const fields = new Map<string, z.ZodType>([
  ["startDateTime", z.iso.datetime()],
  ["endDateTime", z.iso.datetime()],
  ["TimeZoneStandard", z.enum(["Iana", "Windows"])],
  ["queryString", keywords],
  ["q", keywords],
  ["search", keywords],
  ["address", z.string().regex(/^[A-Z]{1,3}[1-9]\d{0,5}(:[A-Z]{1,3}[1-9]\d{0,5})?$/)],
  ["path", z.string().regex(/^(sites|teams)\/[a-zA-Z0-9_-]{1,100}$/)],
  ["top", z.int().min(1).max(100)],
  ["size", z.int().min(1).max(100)],
  ["skip", z.int().min(0).max(10000)],
  ["from", z.int().min(0).max(10000)],
]);
function field(name: string) {
  const schema = fields.get(name) ?? (name.endsWith("Id") && identifier);
  if (!schema) throw Error("Unreviewed operation parameter");
  return schema;
}

function validator(operation: string, rule: z.infer<typeof entry>) {
  if (rule.approval && rule.effect !== "read" && creates.has(operation)) return creates.get(operation)!;
  if (rule.effect !== "read" || !rule.required || !rule.optional || rule.approval)
    throw Error("Unknown execution policy");
  const shape: Record<string, z.ZodType> = {};
  for (const name of rule.required) shape[name] = field(name);
  for (const name of rule.optional) shape[name] = field(name).optional();
  if (operation === "list-chat-messages" || operation === "list-chats")
    shape.top = z.int().min(1).max(50).optional();
  if (operation === "search-sharepoint-sites") shape.search = keywords;
  if (operation === "get-sharepoint-site-by-path")
    shape.siteId = z.string().regex(/^[a-z0-9-]{1,63}\.sharepoint\.com$/);
  return z.strictObject(shape);
}

const registry = new Map(
  Object.entries(manifest.operations).flatMap(([operation, rule]) => {
    if (rule.withheld) return [];
    const args = validator(operation, rule);
    return [
      [operation, { ...rule, operation, args, schema: z.toJSONSchema(args, { target: "draft-7" }) }] as const,
    ];
  }),
);
export type Operation = NonNullable<ReturnType<typeof registry.get>>;

// Supply only the names from resolveSelection. Graph scopes alone can describe
// several different grants, especially the cross-service tier.
export function operationFor(tools: readonly string[], name: string) {
  return tools.includes(name) ? registry.get(name) : undefined;
}

export const searchSchema = z.strictObject({
  query: z.string().trim().min(1).max(128).optional(),
  area: z
    .string()
    .regex(/^[a-z-]{1,40}$/)
    .optional(),
  operation: z
    .string()
    .regex(/^[a-z0-9-]{1,100}$/)
    .optional(),
  cursor: z.string().max(1024).optional(),
});
const aliases = new Map([
  ["email", "mail"],
  ["outlook", "mail"],
  ["meeting", "calendar"],
  ["meetings", "calendar"],
  ["onedrive", "drive"],
  ["document", "file"],
  ["inbox", "mail"],
  ["todo", "task"],
]);
const analysis = {
  version: "daily-v1",
  reads: "Set arguments to {}. from is the first UTC day. days is 1–31. The broker supplies the time range.",
  signature: "function analyze(inputs) { return {rows: []} }",
  limits: "1–4 reads as input1..input4, 100 rows each, 16 KiB JS, 8 KiB result, 15s total",
  privacy: "Azure receives your full program and projected fields. Never embed data or secrets.",
  example: "input1=[{day:'2026-01-01',isRead:false}] => {rows:[{day:'2026-01-01',unread:1,meetings:0}]}",
  result: "At most one row per requested UTC day. Include day, unread and meetings only. Both counts must be integers from 0 to 400. Check truncated before using totals.",
  ...cost,
};
export function search(c: Config, pk: string, preset: string, tools: readonly string[], input: unknown) {
  const parsed = searchSchema.safeParse(input);
  if (!parsed.success) throw new HttpError(400);
  const { query, area, operation, cursor } = parsed.data;
  if (operation && (query || area)) throw new HttpError(400);
  const binding = digest(JSON.stringify([pk, preset, revision, query, area, operation]));
  let offset = 0;
  if (cursor !== undefined) {
    try {
      const page = decode<{ binding: string; offset: number }>(c, "search", cursor);
      if (page.binding !== binding || !Number.isSafeInteger(page.offset) || page.offset < 1) throw Error();
      offset = page.offset;
    } catch {
      throw new HttpError(400);
    }
  }
  const next = (offset: number) => encode(c, "search", { binding, offset }, 300);
  if (operation) {
    const match = operationFor(tools, operation);
    if (!match) return { revision, items: [] };
    const details = {
      operation,
      area: match.area,
      effect: match.effect,
      approval: !!match.approval,
      ...(match.projection && {
        analysis: {
          ...analysis,
          fields:
            match.projection === "mail"
              ? "day (UTC received date), isRead (boolean)"
              : "day (UTC start date), isCancelled (boolean)",
        },
      }),
    };
    if (Buffer.byteLength(JSON.stringify(match.schema)) <= 3200)
      return { revision, ...details, schema: match.schema, offset: 0, nextCursor: undefined };
    // Return independently addressable property groups. Required fields are repeated.
    const { properties, ...root } = match.schema;
    const required = new Set(root.required);
    const all = Object.entries(properties ?? {});
    const entries = all.filter(([key]) => !required.has(key));
    if (offset && offset >= entries.length) throw new HttpError(400);
    const part = [...all.filter(([key]) => required.has(key)), ...entries.slice(offset, offset + 4)];
    return {
      revision,
      ...details,
      schema: { ...root, properties: Object.fromEntries(part) },
      offset,
      ...(offset + 4 < entries.length && { nextCursor: next(offset + 4) }),
    };
  }
  const terms =
    query
      ?.toLowerCase()
      .split(/[\s-]+/)
      .map((t) => [t, aliases.get(t) ?? t]) ?? [];
  const ranked = tools
    .flatMap((name) => {
      const rule = registry.get(name);
      if (!rule || (area && rule.area !== area)) return [];
      const intent =
        rule.projection === "mail"
          ? "unread inbox"
          : rule.projection === "calendar"
            ? "upcoming meetings"
            : "";
      const words = (rule.area + " " + name + " " + intent + " " + (rule.description ?? "")).toLowerCase();
      if (!terms.every((options) => options.some((t) => words.includes(t)))) return [];
      const score =
        name === query
          ? 100
          : terms.filter((options) => options.some((t) => name.includes(t) || intent.includes(t))).length;
      return [{ name, rule, score }];
    })
    .sort((a, b) => b.score - a.score || (a.name < b.name ? -1 : 1));
  const items = ranked.slice(offset, offset + 8).map(({ name, rule }) => ({
    operation: name,
    area: rule.area,
    effect: rule.effect,
    path: rule.approval ? "approval" : rule.projection ? "direct+analysis" : "direct",
  }));
  return { revision, items, ...(offset + 8 < ranked.length && { nextCursor: next(offset + 8) }) };
}
