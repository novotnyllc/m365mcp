import { guid } from "./config.ts";
import type { ServerResponse } from "node:http";
import type { Identity } from "./store/types.ts";

const events = [
  "consent_approved", "consent_cancelled", "grant_issued", "grant_refreshed", "revocation_requested", "replay_revoked", "mcp_request",
] as const;
type Event = typeof events[number];
const decisions = new WeakMap<ServerResponse, { event: Event; tid?: string; oid?: string }>();

export function mark(res: ServerResponse, event: Event, user?: Identity) {
  decisions.set(res, { event, tid: user?.tid, oid: user?.oid });
}
export function logResponse(res: ServerResponse, write?: (line: string) => void) {
  log({ status: res.statusCode, ...decisions.get(res) }, write);
}

// Only project trusted fields. Even a request path can carry a transaction identifier.
export function log(
  { status, tid, oid, event }: { status: number; tid?: string; oid?: string; event?: Event },
  write: (line: string) => void = console.log,
) {
  const identity = guid.safeParse(tid).success && guid.safeParse(oid).success ? { tid, oid } : {};
  const decision = event && events.includes(event) ? { event } : {};
  write(JSON.stringify({ status: Number.isInteger(status) ? status : 500, ...decision, ...identity }));
}
