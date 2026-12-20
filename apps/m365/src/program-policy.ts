import { rights } from "@m365mcp/graph/src/mail.ts";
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
