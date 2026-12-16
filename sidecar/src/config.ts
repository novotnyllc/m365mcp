import { readFileSync } from "node:fs";
import { isDeepStrictEqual } from "node:util";
import { listenerDigest } from "./catalog.ts";
import { z } from "zod";
import { permissionGroups, validCatalog } from "./permissions.ts";

export const guid = z.guid().toLowerCase();
export const tenantId = guid.refine(
  (id) => !["9188040d-6c67-4c5b-b112-36a304b66dad", "f8cdef31-a31e-4b4a-93e4-5f571e91255a"].includes(id),
);
const domain = z
  .string()
  .max(253)
  .toLowerCase()
  .regex(/^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z][a-z0-9-]{0,61}[a-z0-9]$/);
const tenant = z.union([tenantId, domain]);
const subject = z
  .string()
  .toLowerCase()
  .refine((value) => {
    const [t, id, extra] = value.split("/");
    return extra === undefined && tenant.safeParse(t).success && guid.safeParse(id).success;
  });
const csv = <T extends z.ZodType<string, string>>(entry: T) =>
  z
    .string()
    .transform((raw) => raw.split(",").map((item) => item.trim()))
    .pipe(z.array(entry).min(1));
const json = <T extends z.ZodType>(schema: T) =>
  z
    .string()
    .transform((raw, ctx) => {
      try {
        return JSON.parse(raw);
      } catch {
        ctx.addIssue({ code: "custom", message: "Invalid JSON" });
        return z.NEVER;
      }
    })
    .pipe(schema);

const secureOrigin = z
  .string()
  .refine((value) => {
    const u = URL.parse(value);
    return u && u.protocol === "https:" && (value === u.origin || value === u.origin + "/");
  })
  .transform((value) => new URL(value).origin);
const origin = z.union([
  secureOrigin,
  z.string().refine((value) => {
    const u = URL.parse(value);
    return u && u.protocol === "http:" && ["127.0.0.1", "[::1]"].includes(u.hostname) && value === u.origin;
  }),
]);
const host = z
  .string()
  .regex(/^[a-z0-9.:-]+$/)
  .refine((value) => URL.parse("https://" + value)?.host === value);
const kid = z.string().regex(/^[a-zA-Z0-9_-]{1,64}$/);
const keyring = z
  .record(
    kid,
    z.base64().refine((raw) => Buffer.from(raw, "base64").length === 32),
  )
  .transform((keys) => new Map(Object.entries(keys).map(([id, key]) => [id, Buffer.from(key, "base64")])));
const presets = z
  .array(
    z.strictObject({
      name: z.string().trim().min(1).max(100),
      origin,
      tools: z.array(z.string().min(1)).optional(),
    }),
  )
  .min(1)
  .refine(
    (list) =>
      new Set(list.map((p) => p.name)).size === list.length &&
      list.every((p, i) => p.tools || !list.slice(i + 1).some((next) => p.origin === next.origin)),
  );
const route = z.strictObject({
  path: z
    .string()
    .regex(/^\/[a-zA-Z0-9_-]+$/)
    .refine(
      (p) =>
        ![
          "/mcp",
          "/authorize",
          "/callback",
          "/consent",
          "/token",
          "/revoke",
          "/register",
          "/readyz",
          "/healthz",
        ].includes(p),
    ),
  origins: z.array(origin).min(1),
});
const scopes = z
  .string()
  .transform((s) => s.trim().split(/ *, *| +/))
  .pipe(z.array(z.string().regex(/^[\x21\x23-\x2B\x2D-\x5B\x5D-\x7E]+$/)).min(1));
const flag = z
  .enum(["true", "false"])
  .default("false")
  .transform((value) => value === "true");
const seconds = z
  .string()
  .regex(/^[1-9]\d*$/)
  .transform(Number)
  .pipe(z.int().positive().max(2147483647));

export const cosmosConfig = z.object({
  COSMOS_ENDPOINT: z
    .string()
    .transform((value) => value.replace(/^(https:\/\/[^/:?#]+):443\/?$/, "$1"))
    .pipe(secureOrigin),
  COSMOS_DATABASE: z.string().regex(/^[a-zA-Z0-9_-]+$/),
});
const settings = cosmosConfig.extend({
  PUBLIC_BASE_URL: secureOrigin,
  ALLOWED_HOSTS: csv(host),
  ENTRA_CLIENT_ID: guid,
  UAMI_CLIENT_ID: guid.optional(),
  ENTRA_CLIENT_SECRET: z.string().min(1).optional(),
  ALLOWED_TENANTS: csv(tenant).default([]),
  ALLOWED_SUBJECTS: csv(subject).default([]),
  ALLOWED_SCOPES: scopes,
  ENTRA_SCOPES: scopes.optional(),
  PRESETS: json(presets),
  ANALYSIS_PAUSED: z.enum(["true", "false"]).default("true").transform(value => value === "true"),
  M365_LISTENER_DIGEST: z.literal(listenerDigest).optional(),
  PERMISSION_GROUPS: json(permissionGroups).optional(),
  PASSTHROUGH: json(z.array(route)).default([]),
  MASTER_KEYS: json(keyring),
  ACTIVE_KID: kid.optional(),
  ALLOW_DCR: flag,
  ALLOW_GUESTS: flag,
  PRIVATE_REDIRECT_SCHEMES: csv(z.string().regex(/^[a-z][a-z0-9+-]*(?:\.[a-z0-9-]+)+$/)).default([]),
  ALLOWED_CIMD_CLIENTS: csv(
    z.string().refine((value) => {
      const u = URL.parse(value);
      return u && u.protocol === "https:" && !u.port && !u.username && !u.password && !u.hash && u.href === value;
    }),
  ).default([]),
  ABSOLUTE_GRANT_TTL_S: seconds.optional(),
  MCP_BODY_LIMIT_BYTES: seconds.default(10 * 1024 * 1024),
  TRUSTED_PROXY_MODE: z.enum(["none", "aca", "cloudflare"]).default("none"),
});

const m365 = permissionGroups.parse(
  JSON.parse(readFileSync(new URL("../../infra/m365-permissions.json", import.meta.url), "utf8")),
);

export function parseConfig(env: NodeJS.ProcessEnv) {
  const result = settings.safeParse(env);
  if (!result.success)
    throw new Error("Invalid configuration: " + result.error.issues.map((issue) => issue.path[0]).join(", "));
  const c = result.data;
  const active = c.ACTIVE_KID ?? (c.MASTER_KEYS.size === 1 && c.MASTER_KEYS.keys().next().value);
  if (!active || !c.MASTER_KEYS.has(active)) throw new Error("Invalid ACTIVE_KID or MASTER_KEYS");
  if (!!c.ENTRA_CLIENT_SECRET === !!c.UAMI_CLIENT_ID) throw new Error("Select exactly one Entra credential");
  if (!c.ALLOWED_TENANTS.length && !c.ALLOWED_SUBJECTS.length) throw new Error("Missing tenant policy");
  if (!c.ALLOWED_HOSTS.includes(new URL(c.PUBLIC_BASE_URL).host)) throw new Error("Missing public host");
  if (c.ENTRA_SCOPES?.some((s) => !c.ALLOWED_SCOPES.includes(s))) throw new Error("Disallowed scope");
  if (c.ENTRA_SCOPES && new Set(c.ENTRA_SCOPES).size !== c.ENTRA_SCOPES.length) throw new Error("Duplicate scope");
  if (c.PERMISSION_GROUPS && !validCatalog(c.PERMISSION_GROUPS, c.PRESETS, c.ENTRA_SCOPES ?? c.ALLOWED_SCOPES))
    throw new Error("Invalid PERMISSION_GROUPS");
  // Transport and deployment profile are independent. Do not permit a
  // pinned M365 policy to silently revert to named grants on any proxy.
  const analysisConfigured = env.ANALYSIS_CONTROLLER_URL !== undefined || env.ANALYSIS_SIGNING_KEY !== undefined;
  if (isDeepStrictEqual(c.PERMISSION_GROUPS, m365) !== !!c.M365_LISTENER_DIGEST ||
      (analysisConfigured && !c.M365_LISTENER_DIGEST))
    throw new Error("M365_LISTENER_DIGEST and pinned PERMISSION_GROUPS must match");
  if (c.PASSTHROUGH.some((r) => r.origins.some((o) => c.PRESETS.some((p) => p.origin === o)))) {
    throw new Error("Download routes require isolated origins");
  }
  return { ...c, ACTIVE_KID: active };
}

export type Config = ReturnType<typeof parseConfig>;
export type Preset = Config["PRESETS"][number];
