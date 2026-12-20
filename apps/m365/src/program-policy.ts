import { reviewedProgramRead } from "./program-reads.ts";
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

function matches(required: Right, active: GraphGrant["rights"][number] | undefined): boolean {
  return !!active && active.id === required.id && active.revision === required.revision && active.effect === required.effect &&
    ("mode" in active ? active.mode : undefined) === required.mode && active.limits === required.limits &&
    active.scopes.length === required.scopes.length && required.scopes.every(scope => active.scopes.includes(scope));
}

export function canRun(grant: Pick<GraphGrant, "rights">): boolean {
  return [read, programRight].every(required => grant.rights.some(right => matches(required, right)));
}

// The deployment's reviewed selection must explicitly include each of these
// operations. Adding a contract to the direct reader alone never opts it in.
export function programSupported({ operation, right, transport }: ReadContract) {
  const { op, topic } = operation;
  return op === right.id && right.effect === "read" && transport.authority === op &&
    (transport.method === "GET" || (op === "calendar.availability.schedule" &&
      transport.method === "POST" && transport.path === "/me/calendar/getSchedule")) &&
    reviewedProgramRead(op) === [topic, right.revision, right.limits].join(":");
}

export function programReadName(op: string) {
  return !!reviewedProgramRead(op) || operations.some(action => action.op === op);
}

// Exact-name lookup is a direct-only alternative to listing a business drive.
// Programs retain the original listing prerequisite and reference sources.
const directLookup = "files.drive.root.byName.get";

export function programPermissions(programReads: readonly ReadContract[]): Right[] {
  const seen = new Set<string>();
  for (const contract of programReads) {
    if (!programSupported(contract) || seen.has(contract.right.id)) throw Error("Invalid program read selection");
    seen.add(contract.right.id);
  }
  return Array.from(Map.groupBy(programReads, c => c.operation.topic), ([topic, members]) => {
    const exact = members.map(({ right: r }) => [r.id, r.revision, r.limits]).sort();
    const needsListing = members.some(({ right }) => right.requiresAny?.some(group => group.includes(directLookup)));
    return Object.freeze({
      ...(needsListing && { requiresRights: ["files.drive.root.children.list"] }),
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
  // Exclude the issuer itself even when an independent listing also makes a
  // consumer reachable. The bridge passes only these direct rights to MailReader.
  const expected: Right[] = [...reads.map(c => c.right).filter(r => r.id !== directLookup), ...permissions];
  const targets = programReads.map(({ operation: { op, topic } }) => [op, topic + ".programs"] as const);
  return (grant: Access) => {
    const direct = new Set<string>();
    const allowed = Object.assign(new Set<string>(), { direct });
    const actual = new Map(grant.rights.map(r => [r.id, r]));
    if (actual.size !== grant.rights.length) return allowed;
    if (canRun(grant)) {
      direct.add(read.id);
      for (const action of operations) allowed.add(action.op);
    }
    if (!permissions.length) return allowed;
    const effective = reachable(expected.filter(r => matches(r, actual.get(r.id))), "selected");
    const ids = new Set(effective.map(r => r.id));
    for (const right of effective) if (right.mode === undefined) direct.add(right.id);
    for (const [op, permission] of targets) {
      if (direct.has(op) && ids.has(permission)) allowed.add(op);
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
