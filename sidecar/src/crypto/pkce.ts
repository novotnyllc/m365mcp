import { createHash, randomBytes, timingSafeEqual } from "node:crypto";

export const random = (bytes = 32) => randomBytes(bytes).toString("base64url");
export const challenge = (verifier: string) => createHash("sha256").update(verifier).digest("base64url");
export function equal(a: string, b: string) {
  const left = Buffer.from(a);
  const right = Buffer.from(b);
  return left.length === right.length && timingSafeEqual(left, right);
}
