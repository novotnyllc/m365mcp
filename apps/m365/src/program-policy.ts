import { rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";

const [read] = rights;
export const programRight = {
  id: "mail.programs",
  revision: "1",
  mode: "program",
  effect: "read",
  label: "Run JavaScript on mail",
  description: "Requires Read mail. Run isolated code over permitted mail results. Changes still require separate access and approval.",
  scopes: read.scopes,
} as const;

export function canRun(grant: GraphGrant): boolean {
  return [read, programRight].every(required => grant.rights.some(right =>
    right.id === required.id && right.revision === required.revision && right.effect === required.effect &&
    required.scopes.every(scope => right.scopes.includes(scope)) &&
    (!("mode" in required) || ("mode" in right && right.mode === required.mode))));
}
