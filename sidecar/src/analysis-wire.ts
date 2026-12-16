// Shared by the sidecar and the private controller. No Azure or Graph credentials here.
import { createHmac, timingSafeEqual } from "node:crypto";
import { z } from "zod";
import { allowance } from "./analysis-cost.ts";
import { checkKeys } from "./http/request.ts";

export { allowance, timeout } from "./analysis-cost.ts";
export const maxRequest = 384 * 1024;
export const maxResult = 8192;

export function secret(raw: string | undefined) {
  const key = Buffer.from(raw ?? "", "base64");
  if (key.length !== 32 || key.toString("base64") !== raw) throw Error("Invalid analysis key");
  return key;
}

export function audience(raw: string | undefined) {
  if (!raw || !/^https:\/\/[a-z0-9-]+\.internal\.[a-z0-9-]+\.eastus2\.azurecontainerapps\.io$/.test(raw))
    throw Error("Invalid analysis controller origin");
  return raw;
}

export function mac(key: Buffer, purpose: string, ...fields: unknown[]) {
  return createHmac("sha256", key)
    .update(JSON.stringify(["analysis-v1", purpose, ...fields]))
    .digest("hex");
}

export function verify(expected: string, signature: string | null) {
  if (
    !signature ||
    !/^[0-9a-f]{64}$/.test(signature) ||
    !timingSafeEqual(Buffer.from(expected), Buffer.from(signature))
  )
    throw Error();
}

export function parseJson(text: string): unknown {
  checkKeys(text);
  return JSON.parse(text);
}

export const reference = z.string().regex(/^[a-f0-9]{32}$/);
const date = z.iso.date().refine((d) => !d.startsWith("0000"));
export const binding = z.strictObject({
  run: reference,
  grant: reference,
  tenant: reference,
  digest: z.string().regex(/^[a-f0-9]{64}$/),
  seconds: z.literal(allowance),
  deadline: z.int().positive(),
});
export type Binding = z.infer<typeof binding>;
export const planSchema = z
  .strictObject({
    revision: z.string().regex(/^v1\.[a-zA-Z0-9_-]{22}$/),
    shape: z.literal("daily-v1"),
    from: date,
    days: z.int().min(1).max(31),
    reads: z
      .array(z.enum(["list-mail-messages", "get-calendar-view"]))
      .min(1)
      .max(4),
    program: z
      .string()
      .min(1)
      .refine((s) => s.isWellFormed() && Buffer.byteLength(s) <= 16384),
  })
  .refine((p) => Date.parse(p.from) + p.days * 86400000 <= Date.parse("9999-12-31"));
export type Plan = z.infer<typeof planSchema>;
export function planDigest(key: Buffer, plan: Plan) {
  return mac(key, "plan", plan.revision, plan.shape, plan.from, plan.days, plan.reads, plan.program);
}
const mail = z.array(z.strictObject({ day: date, isRead: z.boolean() })).max(100);
const calendar = z.array(z.strictObject({ day: date, isCancelled: z.boolean() })).max(100);

function inRange(plan: Plan, day: string) {
  return day >= plan.from && Date.parse(day) < Date.parse(plan.from) + plan.days * 86400000;
}

// Rebuild only the approved aliases and row types, even inside the controller.
export function projections(plan: Plan, raw: unknown) {
  const shape: Record<string, typeof mail | typeof calendar> = {};
  plan.reads.forEach((op, index) => {
    shape["input" + (index + 1)] = op === "list-mail-messages" ? mail : calendar;
  });
  const inputs = z.strictObject(shape).parse(raw);
  if (
    Object.values(inputs).some((rows) => rows.some(({ day }) => !inRange(plan, day))) ||
    Buffer.byteLength(JSON.stringify(inputs)) > 256 * 1024
  )
    throw Error();
  return inputs;
}
const count = z.int().min(0).max(400);
const aggregate = z.strictObject({
  rows: z.array(z.strictObject({ day: date, unread: count, meetings: count })).max(31),
});
export function validateResult(plan: Plan, raw: unknown) {
  const result = aggregate.parse(raw);
  const days = result.rows.map((r) => r.day);
  if (
    days.some((d) => !inRange(plan, d)) ||
    new Set(days).size !== days.length ||
    Buffer.byteLength(JSON.stringify(result)) > maxResult
  )
    throw Error();
  return result;
}

export const launch = binding.extend({ plan: planSchema, inputs: z.unknown() });
export const reconcile = z.strictObject({ nonce: reference, deadline: z.int().positive() });
export type Purpose = "reserve" | "launch" | "cancel" | "reconcile";
export const reply = z.discriminatedUnion("status", [
  z.strictObject({ status: z.literal("complete"), result: aggregate }),
  z.strictObject({
    status: z.enum([
      "reserved",
      "pending",
      "closed",
      "conflict",
      "quota",
      "configuration",
      "unavailable",
      "reconciled",
    ]),
  }),
]);
export type Reply = z.infer<typeof reply>;

// Sign the exact transmitted bytes, including the deadline, the opaque run and
// the canonical request digest. Domain separation prevents response reflection.
export function client(origin: string, key: Buffer, send = fetch) {
  return async (purpose: Purpose, request: { deadline: number }, signal: AbortSignal) => {
    const body = JSON.stringify(request);
    if (Buffer.byteLength(body) > maxRequest) throw Error();
    const signature = mac(key, purpose, origin, body);
    const response = await send(origin + "/" + purpose, {
      method: "POST",
      redirect: "error",
      signal,
      body,
      headers: { "Content-Type": "application/json", "x-analysis-signature": signature },
    });
    const reader = response.body?.getReader();
    if (!reader) throw Error();
    const parts: Uint8Array[] = [];
    let length = 0;
    try {
      if (response.status !== 200 || response.headers.get("content-type") !== "application/json")
        throw Error();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        length += value.length;
        if (length > maxResult + 256) throw Error();
        parts.push(value);
      }
    } finally {
      await reader.cancel().catch(() => {});
    }
    signal.throwIfAborted();
    if (Date.now() >= request.deadline) throw Error();
    const text = new TextDecoder("utf-8", { fatal: true }).decode(Buffer.concat(parts));
    verify(mac(key, "response", signature, text), response.headers.get("x-analysis-signature"));
    return reply.parse(parseJson(text));
  };
}
