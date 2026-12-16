import { createCipheriv, createDecipheriv, hkdfSync, randomBytes } from "node:crypto";
import type { Config } from "../config.ts";
import type { Envelope, Metadata } from "../store/types.ts";

export type PurposeBlob = "state" | "registration" | "consent" | "search" | "page"
  | "action-link" | "action-state" | "action-review-v2" | "action-start" | "action-token";
type Binding = Metadata | PurposeBlob;
function derive(c: Config, binding: Binding, secret: Buffer, kid: string, salt: Buffer) {
  const master = c.MASTER_KEYS.get(kid);
  if (!master || salt.length !== 32 || (typeof binding !== "string" && secret.length !== 32)) throw Error();
  const key = hkdfSync("sha384", Buffer.concat([master, secret]), salt, "envelope:v1:" + kid, 32);
  const fields =
    typeof binding === "string"
      ? [binding]
      : [
          binding.type,
          binding.id,
          binding.pk,
          binding.status,
          binding.tid,
          binding.oid,
          binding.client_id,
          binding.preset,
          binding.scopes,
          binding.created_at,
          binding.last_used_at,
          binding.idle_expiry,
          binding.absolute_expiry,
          // Preserve the original AAD for records issued without a replay proof.
          ...(binding.code_replay_proof === undefined ? [] : [binding.code_replay_proof]),
        ];
  return { key, aad: Buffer.from(JSON.stringify([1, kid, ...fields])) };
}
export function seal(c: Config, binding: Binding, secret: Buffer, data: unknown): Envelope {
  const kid = c.ACTIVE_KID;
  const salt = randomBytes(32);
  const iv = randomBytes(12);
  const { key, aad } = derive(c, binding, secret, kid, salt);
  const cipher = createCipheriv("aes-256-gcm", key, iv);
  cipher.setAAD(aad);
  const ciphertext = Buffer.concat([cipher.update(JSON.stringify(data)), cipher.final()]);
  return {
    version: 1,
    kid,
    salt: salt.toString("base64url"),
    iv: iv.toString("base64url"),
    ciphertext: ciphertext.toString("base64url"),
    tag: cipher.getAuthTag().toString("base64url"),
  };
}
export function open<T>(c: Config, binding: Binding, secret: Buffer, box: Envelope): T {
  const iv = Buffer.from(box.iv, "base64url");
  if (box.version !== 1 || iv.length !== 12) throw Error();
  const { key, aad } = derive(c, binding, secret, box.kid, Buffer.from(box.salt, "base64url"));
  const cipher = createDecipheriv("aes-256-gcm", key, iv, { authTagLength: 16 });
  cipher.setAAD(aad);
  cipher.setAuthTag(Buffer.from(box.tag, "base64url"));
  return JSON.parse(
    Buffer.concat([cipher.update(Buffer.from(box.ciphertext, "base64url")), cipher.final()]).toString(),
  );
}
