import { groupMembership } from "../../../packages/graph/src/reads/mail-groups.ts";
import type { Resolution } from "../resolution.ts";

const { id: transportId, operationId, ...proof } = groupMembership.transport;
if (operationId !== "me.ListMemberOf" || proof.path !== "/me/memberOf") throw new Error("Unexpected membership source");

const reason = "Both direct membership references document GroupMember.Read.All. Use only the signed-in user's groups. " +
  "Select id, displayName and groupTypes to identify Unified groups. Do not use indexed filters, transitive lookup or directory roles.";
export const groupMailProofs: readonly Resolution[] = [
  { ...proof, sourceId: "v1.0:me.ListMemberOf", transportId, kind: "selected", reason },
  { ...proof, sourceId: "beta:me.ListMemberOf", transportId, version: "beta", kind: "alternate", reason },
];
