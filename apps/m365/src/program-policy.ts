import { createHash } from "node:crypto";
import type { Right } from "@m365mcp/broker/src/grants.ts";
import { reachable } from "@m365mcp/broker/src/reachability.ts";
import type { ReadContract } from "@m365mcp/graph/src/contracts.ts";
import { operations, rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";

const [read] = rights;
export const programRight = {
  id: "mail.programs",
  revision: "1",
  mode: "program",
  requiresEligible: read.id,
  effect: "read",
  label: "Run JavaScript on mail",
  description: "Programs can run only while Read mail is also selected. Restoring Read mail turns them back on. Changes require separate access and approval.",
  scopes: [],
} as const;

export function canRun(grant: Pick<GraphGrant, "rights">): boolean {
  return [read, programRight].every(required => grant.rights.some(right =>
    right.id === required.id && right.revision === required.revision && right.effect === required.effect &&
    required.scopes.every(scope => right.scopes.includes(scope)) &&
    (!("mode" in required) || ("mode" in right && right.mode === required.mode))));
}

// The deployment's reviewed selection must explicitly include each of these
// operations. Adding a contract to the direct reader alone never opts it in.
const supported = new Set([
  "calendar.groups.list", "calendar.groups.get", "calendar.personal.default", "calendar.personal.events",
  "people.contacts.list", "people.contacts.get",
  "tasks.todo.lists", "tasks.todo.list", "tasks.todo.tasks", "tasks.todo.task",
]);

export function programSupported({ operation, right, transport }: ReadContract) {
  return supported.has(operation.op) && operation.op === right.id && right.revision === "1" &&
    right.effect === "read" && transport.method === "GET" && transport.version === "v1.0";
}

export function programReadName(op: string) {
  return supported.has(op) || operations.some(action => action.op === op);
}

export function programPermissions(programReads: readonly ReadContract[]): Right[] {
  const seen = new Set<string>();
  for (const contract of programReads) {
    if (!programSupported(contract) || seen.has(contract.right.id)) throw Error("Invalid program read selection");
    seen.add(contract.right.id);
  }
  return Array.from(Map.groupBy(programReads, c => c.operation.topic), ([topic, members]) => {
    const exact = members.map(({ right: r }) => [r.id, r.revision, r.limits]).sort();
    return Object.freeze({
      id: topic + ".programs", mode: "program", effect: "read", scopes: [],
      revision: createHash("sha256").update(JSON.stringify(exact)).digest("base64url"),
      requiresAny: [members.map(c => c.right.id).sort()],
      label: "Run JavaScript on " + members[0]?.operation.source,
      description: "Programs can use only the read actions you select in this topic.",
    });
  });
}

type Access = Pick<GraphGrant, "rights">;
type Reads = readonly ReadContract[];
export type ProgramSelection = { programReads: Reads; reads: Reads };

// Rebuild effective authority from reviewed contracts, never from caller-supplied
// dependencies. Producer rights for opaque references remain ordinary read rights.
export function programAccess(programReads: Reads = [], reads: Reads = programReads) {
  const permissions = programPermissions(programReads);
  if (programReads.some(c => !reads.includes(c))) throw Error("Unregistered program read");
  const expected = [...reads.map(c => c.right), ...permissions];
  return (grant: Access) => {
    const allowed = new Set<string>();
    if (canRun(grant)) for (const action of operations) allowed.add(action.op);
    if (!permissions.length) return allowed;
    const actual = new Map(grant.rights.map(r => [r.id, r]));
    if (actual.size !== grant.rights.length) return new Set<string>();
    const effective = reachable(expected.filter((r: Right) => {
      const active = actual.get(r.id);
      return active && active.revision === r.revision && active.effect === r.effect &&
        ("mode" in active ? active.mode : undefined) === r.mode && active.limits === r.limits &&
        active.scopes.length === r.scopes.length && r.scopes.every(scope => active.scopes.includes(scope));
    }), "selected");
    const ids = new Set(effective.map(r => r.id));
    for (const { operation: { op, topic } } of programReads) {
      if (ids.has(op) && ids.has(topic + ".programs")) allowed.add(op);
    }
    return allowed;
  };
}

export function canRunPrograms(grant: Access, programReads?: Reads, reads?: Reads) {
  return programAccess(programReads, reads)(grant).size > 0;
}

export function canProgramRead(grant: Access, op: string, programReads?: Reads, reads?: Reads) {
  return programAccess(programReads, reads)(grant).has(op);
}
