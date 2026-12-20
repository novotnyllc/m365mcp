import { Buffer } from "node:buffer";
import { createHash } from "node:crypto";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { programRight } from "./program-policy.ts";
import { releasePins } from "./release-pins.ts";
import { release } from "./release-selection.ts";

// Deliberately not JSON. An older or generic broker must reject this value.
const prefix = "m365-v1.";
const limit = 5000;
const invalid = () => new Error("Invalid deployed policy");
function check(value: unknown): asserts value {
  if (!value) throw invalid();
}
function sha256(text: string) {
  return createHash("sha256").update(text).digest("hex");
}

// The Loader remains the independent runtime gate. A disabled Loader does not
// change bit positions or turn a program into an ordinary permission.
const ids = [...release.rights, programRight, ...release.programRights].map(right => right.id).sort();
check(ids.every(id => /^[A-Za-z0-9._-]+$/.test(id)) && new Set(ids.map(id => id.toLowerCase())).size === ids.length);
const index = new Map(ids.map((id, i) => [id, i]));
const snapshot = sha256(JSON.stringify(releasePins));
const map = sha256(JSON.stringify(ids));

const guid = z.string().regex(/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/);
const unique = (items: string[]) => new Set(items).size === items.length;
const names = z.array(z.string().min(1)).refine(unique);
const fields = {
  label: z.string().max(128).refine(value => !!value.trim() && !/[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u.test(value)).optional(),
  invited: z.array(guid).refine(unique), approved: names, reviewed: names,
};
const version = z.string().min(1);
const plain = z.strictObject({
  version, tenants: z.record(guid, z.strictObject({ ...fields, rights: names })),
});
const compact = z.strictObject({
  snapshot: z.literal(snapshot), map: z.literal(map), count: z.literal(ids.length),
  hash: z.string().regex(/^[0-9a-f]{64}$/), version,
  tenants: z.record(guid, z.strictObject({ ...fields, rights: z.strictObject({
    count: z.int().min(0).max(ids.length), bits: z.string(),
  }) })),
});

function read(text: string) {
  const input = parseUniqueJSON(text);
  // Object validators may silently skip the special __proto__ record key.
  check(input && typeof input === "object" && Object.hasOwn(input, "tenants") && "tenants" in input &&
    input.tenants && typeof input.tenants === "object" && !Object.hasOwn(input.tenants, "__proto__"));
  return input;
}

function checkedPolicy(value: unknown) {
  const source = plain.parse(value);
  for (const { rights, approved, reviewed } of Object.values(source.tenants)) {
    check(rights.every(right => index.has(right)));
    check(approved.every(scope => release.delegatedScopes.includes(scope) && reviewed.includes(scope)));
    // Plain recovery policies may anticipate extra scopes returned by Microsoft
    // across releases. Only bare workload names belong in this token ceiling.
    check(reviewed.every(scope => /^[a-zA-Z0-9][\w.-]*$/.test(scope) &&
      !["openid", "profile", "offline_access", "email"].includes(scope.toLowerCase())));
  }
  return source;
}

function canonical(value: unknown) {
  const source = checkedPolicy(value);
  const tenants = Object.fromEntries(Object.entries(source.tenants).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)
    .map(([id, tenant]) => {
      check(tenant.reviewed.every(scope => release.delegatedScopes.includes(scope)));
      return [id, { ...tenant, rights: tenant.rights.toSorted() }] as const;
    }));
  return { version: source.version, tenants };
}

function encode(policy: ReturnType<typeof canonical>) {
  const tenants = Object.fromEntries(Object.entries(policy.tenants).map(([id, tenant]) => {
    const bytes = Buffer.alloc(Math.ceil(ids.length / 8));
    for (const right of tenant.rights) {
      const bit = index.get(right);
      check(bit !== undefined);
      const offset = bit >> 3;
      bytes[offset] = (bytes[offset] ?? 0) | (1 << (bit & 7));
    }
    return [id, { ...tenant, rights: { count: tenant.rights.length, bits: bytes.toString("base64url") } }];
  }));
  const result = prefix + JSON.stringify({ snapshot, map, count: ids.length,
    hash: sha256(JSON.stringify(policy)), version: policy.version, tenants });
  check(Buffer.byteLength(result) < limit);
  return result;
}

export function unpackPolicy(input: string): string {
  try {
    check(input.startsWith(prefix) && Buffer.byteLength(input) < limit);
    const packed = compact.parse(read(input.slice(prefix.length)));
    const tenants = Object.fromEntries(Object.entries(packed.tenants).map(([id, tenant]) => {
      const bytes = Buffer.from(tenant.rights.bits, "base64url");
      check(bytes.length === Math.ceil(ids.length / 8));
      const rights = ids.filter((_, bit) => (bytes[bit >> 3]! & (1 << (bit & 7))) !== 0);
      check(rights.length === tenant.rights.count);
      return [id, { ...tenant, rights }];
    }));
    const policy = canonical({ version: packed.version, tenants });
    // Exact re-encoding also checks the expanded-policy hash, unused bits,
    // canonical base64url, and the single allowed representation of each field.
    check(encode(policy) === input);
    return JSON.stringify(policy);
  } catch {
    throw invalid();
  }
}

export function packPolicy(input: string): string {
  try {
    const policy = canonical(read(input));
    const packed = encode(policy);
    check(unpackPolicy(packed) === JSON.stringify(policy));
    return packed;
  } catch {
    throw invalid();
  }
}

export function deploymentPolicy(input: string): string {
  try {
    if (input.startsWith(prefix)) return unpackPolicy(input);
    // Keep ordinary explicit policies unchanged. Never retry an invalid envelope
    // as plain policy or accept ambiguous keys and mixed representations.
    checkedPolicy(read(input));
    return input;
  } catch {
    throw invalid();
  }
}
