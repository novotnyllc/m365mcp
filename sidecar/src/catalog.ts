import { readFileSync } from "node:fs";
import { z } from "zod";
import { families, outcome, rank, relationships } from "./navigation.ts";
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
      // Permit line breaks but exclude all other control characters from message text.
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
  ["workbookWorksheetId", z.union([identifier, z.string().regex(/^\{[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\}$/)])],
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
  if (creates.has(operation)) {
    if (rule.effect !== (operation === "send-mail" ? "send" : "write")) throw Error("Unexpected write effect");
    return creates.get(operation)!;
  }
  if (rule.effect !== "read" || !rule.required || !rule.optional)
    throw Error("Unknown execution policy");
  const shape: Record<string, z.ZodType> = {};
  for (const name of rule.required) shape[name] = field(name);
  for (const name of rule.optional) shape[name] = field(name).optional();
  if (["list-chat-messages", "list-chats", "list-channel-messages", "list-channel-message-replies"].includes(operation))
    shape.top = z.int().min(1).max(50).optional();
  if (operation === "list-chat-messages") delete shape.skip;
  if (operation === "search-sharepoint-sites") shape.search = keywords;
  if (operation === "get-sharepoint-site-by-path")
    shape.siteId = z.string().regex(/^[a-z0-9-]{1,63}\.sharepoint\.com$/);
  const args = z.strictObject(shape);
  if (operation === "list-mail-messages")
    return args.refine((a) => a.search === undefined || a.skip === undefined)
      .meta({ not: { required: ["search", "skip"] } });
  return args;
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
  family: z.string().regex(/^[a-z-]{1,40}$/).optional(),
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
  const { family, query, area, operation, cursor } = parsed.data;
  if ((operation || family) && (query || area || cursor !== undefined || (operation && family)))
    throw new HttpError(400);
  if (cursor !== undefined && !query && !area) throw new HttpError(400);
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
  const visible = tools.flatMap((name) => registry.get(name) ?? []);
  const paused = c.ANALYSIS_PAUSED !== false;
  const availability = paused ? "paused" : "configured";
  const overview = () => ({
    revision,
    families: families.flatMap(([family, label, areas]) => {
      const matches = visible.filter((rule) => areas.some((a) => rule.area === a));
      const reads = matches.filter((rule) => rule.effect === "read").length;
      return matches.length ? [{ family, label, reads, writes: matches.length - reads }] : [];
    }),
    ...(visible.some((rule) => rule.projection) && { analysis: availability }),
    next: "Discover by family, then area. Use operation alone for its exact schema.",
  });
  const miss = () => ({ ...overview(), items: [], message: "No match. Browse these families." });
  if (family) {
    const areas = families.find(([key]) => key === family)?.[2].flatMap((area) => {
      const matches = visible.filter((rule) => rule.area === area);
      const example = rank(matches)[0];
      return example ? [{ area, count: matches.length, example: example.operation }] : [];
    });
    return areas?.length ? { revision, areas, next: "Discover by area." } : miss();
  }
  function summary(rule: Operation) {
    return {
      operation: rule.operation, area: rule.area, effect: rule.effect,
      tool: rule.effect === "read" ? "read" : "write",
      outcome: outcome(rule),
      required: rule.schema.required ?? [],
    };
  }
  if (operation) {
    const match = operationFor(tools, operation);
    if (!match) return miss();
    return {
      revision,
      ...summary(match),
      schema: match.schema,
      inputs: relationships(match, tools),
      outputs: visible.flatMap((target) =>
        relationships(target, tools)
          .filter((link) => link.operation === operation)
          .map(({ argument, field }) => ({ field, operation: target.operation, argument })),
      ),
      usage: match.effect === "read"
        ? "Use revision and arguments. Keep parent IDs. If more, repeat with nextCursor as cursor or report partial coverage."
        : "Include revision, arguments and a unique requestId. Never retry an uncertain change.",
      ...(match.projection && {
        analysis: paused ? { status: availability } : {
          status: availability, ...analysis,
          fields: match.projection === "mail"
            ? "day (UTC received date), isRead (boolean)"
            : "day (UTC start date), isCancelled (boolean)",
        },
      }),
    };
  }
  if (!area && !query) return overview();
  const ranked = rank(visible.filter((rule) => !area || rule.area === area), query);
  if (!ranked.length) return miss();
  const items = ranked.slice(offset, offset + 4).map(summary);
  const result = {
    revision, items, next: "Discover by operation for schema and ID sources.",
    ...(offset + items.length < ranked.length && { nextCursor: next(offset + items.length) }),
  };
  while (items.length > 1 && !fits(result)) {
    items.pop();
    result.nextCursor = next(offset + items.length);
  }
  if (ranked.length === 1) {
    const detail = { ...result, items: [{ ...items[0]!, schema: ranked[0]!.schema }] };
    if (fits(detail)) return detail;
  }
  return result;
}

// Leave room for JSON-RPC, a maximally escaped request ID and protocol metadata.
function fits(result: object) {
  const json = JSON.stringify(result);
  return Buffer.byteLength(json) + Buffer.byteLength(JSON.stringify(json)) <= 3100;
}
