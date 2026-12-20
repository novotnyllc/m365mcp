import assert from "node:assert/strict";
import type { Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { eventRoleOps } from "../../packages/graph/src/event-roles.ts";

// Each documented role lookup is one wire operation with two closed rights: the organizer
// and coOrganizer literals. Only the v1.0 source carries both; no other function literal exists.
export const eventRolePairs: ReadonlyMap<string, readonly [string, string]> = new Map((["webinars", "townhalls"] as const)
  .map(kind => ["v1.0:solutions.virtualEvents." + kind + ".getByUserRole", ["meetings." + kind + ".organizer", "meetings." + kind + ".coOrganizer"]]));

// The registered path pins the role that the source path leaves as a template slot.
export function rolePath(source: Source, transport: Transport) {
  const route = eventRoleOps.get(transport.id);
  if (!route) return;
  const template = "/solutions/virtualEvents/" + route.kind + "/getByUserRole(role='{role}')";
  assert(source.kind === "operation" && eventRolePairs.get(source.id)?.includes(transport.id) && source.path === template &&
    transport.path === template.replace("{role}", route.role) && transport.version === "v1.0" && transport.method === "GET" &&
    transport.scope === "VirtualEvent.Read" && source.scopes.includes(transport.scope), "unverified role lookup route");
  return template;
}
