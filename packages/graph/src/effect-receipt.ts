import { boundedText } from "@m365mcp/broker/src/body.ts";
import type { EffectOutcome } from "./effects.ts";

// Bound into the affected transports and their approval seals. An empty
// acknowledgment is Accepted. Verified changes return no provider identifiers.
export const receiptRevision = "graph:change-receipt:v2";
export const changeResult = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";

// Only a correctly addressed 200/201 may proceed to the operation's evidence
// checks. A matching empty acknowledgment never establishes the resulting state.
export function effectReceipt(response: Response, url: string, expected: 202 | 204 | "recall"): Promise<EffectOutcome>;
export function effectReceipt(response: Response, url: string, expected: number): Promise<EffectOutcome | undefined>;
export async function effectReceipt(response: Response, url: string, expected: number | "recall"): Promise<EffectOutcome | undefined> {
  const { status, headers } = response;
  const misdirected = response.redirected || (response.url !== "" && response.url !== url);
  if (misdirected || status !== (expected === "recall" ? 202 : expected)) {
    void response.body?.cancel().catch(() => {});
    if (!misdirected && [404, 409, 410, 412].includes(status)) return { status: "Rejected", conflict: true };
    if (!misdirected && [400, 401, 403, 405, 413, 415, 422, 429].includes(status)) return { status: "Rejected" };
    return { status: "Unknown" };
  }
  if (status === 200 || status === 201) return;
  // Recall can include server details. Never expose them or follow a location.
  if (expected === "recall") {
    void response.body?.cancel().catch(() => {});
    return { status: "Accepted" };
  }
  const length = headers.get("Content-Length");
  if ((status !== 204 && status !== 202) || response.bodyUsed || (length !== null && length !== "0") ||
      headers.has("Transfer-Encoding") || headers.has("Content-Range") || headers.has("Content-Encoding") ||
      headers.has("Trailer") || (status === 204 && response.body !== null)) {
    void response.body?.cancel().catch(() => {});
    return { status: "Unknown" };
  }
  // Fetch may represent an empty 202 with an open, zero-byte stream.
  if (response.body) {
    try {
      if (await boundedText(response, 1) !== "") return { status: "Unknown" };
    } catch {
      return { status: "Unknown" };
    }
  }
  return { status: "Accepted" };
}
