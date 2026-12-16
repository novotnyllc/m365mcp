import type { ServerResponse } from "node:http";

const events = [
  "consent_approved", "consent_cancelled", "grant_issued", "grant_refreshed", "revocation_requested", "replay_revoked", "mcp_request",
] as const;
type Event = typeof events[number];
const decisions = new WeakMap<ServerResponse, { event: Event }>();

export function mark(res: ServerResponse, event: Event) {
  decisions.set(res, { event });
}
export function logResponse(res: ServerResponse, write?: (line: string) => void) {
  log({ status: res.statusCode, ...decisions.get(res) }, write);
}

// Only project trusted fields. Even a request path can carry a transaction identifier.
export function log(
  { status, event }: { status: number; event?: Event },
  write: (line: string) => void = console.log,
) {
  const decision = event && events.includes(event) ? { event } : {};
  write(JSON.stringify({ status: Number.isInteger(status) ? status : 500, ...decision }));
}
