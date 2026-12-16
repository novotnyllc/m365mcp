import { createHash, createHmac, randomBytes, timingSafeEqual } from "node:crypto";
import type { Config } from "../config.ts";
import { Denied, now } from "../store/types.ts";
import { open, seal } from "./envelope.ts";
import { random } from "./pkce.ts";

type Purpose = "access" | "refresh" | "code" | "txn_cookie";
export type Token = { raw: string; id: string; secret: Buffer };
export const digest = (raw: string) => createHash("sha384").update(raw).digest("base64url");
function mac(key: Buffer, purpose: Purpose, data: Buffer) {
  return createHmac("sha384", key)
    .update("token:v1:" + purpose + ":")
    .update(data)
    .digest()
    .subarray(0, 16);
}
export function issue(c: Config, purpose: Purpose, id = random(16)): Token {
  const secret = randomBytes(32);
  const body = Buffer.concat([Buffer.from(id, "base64url"), secret]);
  const tag = mac(c.MASTER_KEYS.get(c.ACTIVE_KID)!, purpose, body);
  return { raw: Buffer.concat([body, tag]).toString("base64url"), id, secret };
}
export function verify(c: Config, purpose: Purpose, raw: string): Token | null {
  if (raw.length !== 86) return null;
  const bytes = Buffer.from(raw, "base64url");
  if (bytes.length !== 64 || bytes.toString("base64url") !== raw) return null;
  let valid = false;
  for (const key of c.MASTER_KEYS.values()) {
    valid = timingSafeEqual(mac(key, purpose, bytes.subarray(0, 48)), bytes.subarray(48)) || valid;
  }
  return valid ? { raw, id: bytes.subarray(0, 16).toString("base64url"), secret: bytes.subarray(16, 48) } : null;
}
type PurposeBlob = "state" | "registration";
export function encode(c: Config, purpose: PurposeBlob, value: unknown, ttl: number) {
  const box = seal(c, purpose, Buffer.alloc(0), { value, expires: now() + ttl });
  return Buffer.from(JSON.stringify(box)).toString("base64url");
}
export function decode<T>(c: Config, purpose: PurposeBlob, raw: string): T {
  try {
    const bytes = Buffer.from(raw, "base64url");
    if (bytes.toString("base64url") !== raw) throw new Denied();
    const box = JSON.parse(bytes.toString());
    const data = open<{ value: T; expires: number }>(c, purpose, Buffer.alloc(0), box);
    if (data.expires > now()) return data.value;
  } catch {
    /* Reject malformed and unauthenticated blobs identically. */
  }
  throw new Denied();
}
