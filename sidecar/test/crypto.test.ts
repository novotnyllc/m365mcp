import { expect, test } from "vitest";
import { parseConfig } from "../src/config.ts";
import { open, seal } from "../src/crypto/envelope.ts";
import { issue, verify } from "../src/crypto/tokens.ts";
import { env, tid, oid } from "./fixtures.ts";

const keys = parseConfig(env);
const meta = {
  tid,
  oid,
  type: "grant" as const,
  id: "grant",
  pk: "grant:1",
  client_id: "app",
  preset: "Read",
  scopes: ["test"],
  created_at: 1,
  last_used_at: 1,
  idle_expiry: 2,
  absolute_expiry: 3,
  status: "active" as const,
};
test("record and key binding, new randomness and rotation", () => {
  const secret = Buffer.alloc(32, 42);
  const a = seal(keys, meta, secret, "private");
  const b = seal(keys, meta, secret, "private");
  for (const key of ["salt", "iv", "ciphertext"] as const) expect(a[key]).not.toEqual(b[key]);
  const rotated = {
    ...keys,
    ACTIVE_KID: "new",
    MASTER_KEYS: new Map([...keys.MASTER_KEYS, ["new", Buffer.alloc(32, 3)]]),
  };
  expect(open(rotated, meta, secret, a)).toBe("private");
  expect(seal(rotated, meta, secret, "x").kid).toBe("new");
  for (const field of Object.keys(meta)) {
    expect(() => open(keys, { ...meta, [field]: "tamper" }, secret, a)).toThrow();
  }
  expect(() => open(keys, meta, Buffer.alloc(32), a)).toThrow();
  expect(() => open(rotated, meta, secret, { ...a, kid: "new" })).toThrow();
});

test("short canonical MACs bind all purposes", () => {
  const domains = ["access", "refresh", "code", "txn_cookie"] as const;
  for (const domain of domains) {
    const token = issue(keys, domain);
    expect(token.raw).toHaveLength(86);
    expect(verify(keys, domain, token.raw)).toEqual(token);
    for (const other of domains) if (other !== domain) expect(verify(keys, other, token.raw)).toBeNull();
    for (let i = 0; i < 2500; i++) {
      const bad = Buffer.from(token.raw, "base64url");
      bad.writeUint32BE(i);
      expect(verify(keys, domain, bad.toString("base64url"))).toBeNull();
    }
  }
});
