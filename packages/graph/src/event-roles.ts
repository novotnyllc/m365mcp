import type { ReadSpec } from "./contracts.ts";
import type { Fields } from "./projection.ts";

// The only quoted function literals a read contract may contain. Each route is closed:
// the role is pinned in the path, never an argument, and only the two documented roles
// (organizer, coOrganizer) exist for these delegated lookups of the signed-in user's events.
type Kind = "webinars" | "townhalls";
const time = { nullable: { dateTime: "string", timeZone: "string" } } as const;
const event = {
  id: "virtualEventId", displayName: { nullable: "string" }, status: { nullable: "string" }, audience: { nullable: "string" },
  startDateTime: time, endDateTime: time, isRegistrationRequired: { nullable: "boolean" },
} as const;
export const eventFields: Readonly<Record<Kind, Fields>> = {
  webinars: event,
  townhalls: { ...event, isInviteOnly: { nullable: "boolean" } },
};
const pages: Readonly<Record<Kind, string>> = {
  webinars: "virtualeventwebinar-getbyuserrole", townhalls: "virtualeventtownhall-getbyuserrole",
};
const produced: Readonly<Record<Kind, string>> = { webinars: "meetings.webinar", townhalls: "meetings.townhall" };
const roles = ["organizer", "coOrganizer"] as const;
const allowed = new Set(["op", "topic", "source", "label", "description", "terms", "example", "revision", "scope", "target",
  "effect", "version", "method", "path", "operationId", "documentation", "fields", "paging", "skipSelect", "skipTop", "produces"]);

export const eventRoleOps: ReadonlyMap<string, { kind: Kind; role: (typeof roles)[number] }> = new Map(
  (["webinars", "townhalls"] as const).flatMap(kind => roles.map(role => ["meetings." + kind + "." + role, { kind, role }] as const)));

export function roleSegment(role: string) {
  return "getByUserRole(role='" + role + "')";
}

function requireRoute(valid: unknown): asserts valid {
  if (!valid) throw new Error("Invalid Graph read contract");
}

// Returns the single literal segment a reviewed role lookup may use. Any other spec that
// names a role lookup, or any variation of a reviewed one, fails before compilation.
export function eventRoleRoute(spec: ReadSpec) {
  const route = eventRoleOps.get(spec.op);
  if (!route && !/getByUser/i.test(spec.path)) return;
  requireRoute(route);
  const { kind, role } = route;
  const segment = roleSegment(role);
  requireRoute(Object.keys(spec).every(key => allowed.has(key)) && spec.method === "GET" && spec.version === "v1.0" &&
    spec.target === "solutions" && spec.path === "/solutions/virtualEvents/" + kind + "/" + segment &&
    spec.operationId === "solutions.virtualEvents." + kind + ".getByUserRole" && spec.documentation === pages[kind] &&
    spec.scope === "VirtualEvent.Read" && spec.effect === "read" && spec.paging === "page" &&
    spec.skipSelect === true && spec.skipTop === true && JSON.stringify(spec.example) === "{}" &&
    JSON.stringify(spec.fields) === JSON.stringify(eventFields[kind]) &&
    spec.produces?.field === "id" && spec.produces.kind === produced[kind] && Object.keys(spec.produces).length === 2);
  return segment;
}
