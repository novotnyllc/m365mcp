import { groupDirectoryReads, groupMembership } from "../../../packages/graph/src/reads/mail-groups.ts";
import type { Resolution } from "../resolution.ts";

const { id: transportId, operationId, ...proof } = groupMembership.transport;
if (operationId !== "me.ListMemberOf" || proof.path !== "/me/memberOf") throw new Error("Unexpected membership source");

const reason = "Both direct membership references document GroupMember.Read.All. Use only the signed-in user's groups. " +
  "Select id, displayName and groupTypes to identify Unified groups. Do not use indexed filters, transitive lookup or directory roles.";
export const groupMailProofs: readonly Resolution[] = [
  { ...proof, sourceId: "v1.0:me.ListMemberOf", transportId, kind: "selected", reason },
  { ...proof, sourceId: "beta:me.ListMemberOf", transportId, version: "beta", kind: "alternate", reason },
];

const routes = [
  ["mail.groups.summary", "groups.group.GetGroup", "Read only the name and visibility. Confirm the group is Unified and matches the selected group."],
  ["mail.groups.members", "groups.ListMembers", "List available user display names for direct members. Exclude service principals in both versions."],
  ["mail.groups.owners", "groups.ListOwners", "List available user display names for owners. Exclude service principals in both versions."],
] as const;

export const groupDirectoryProofs: readonly Resolution[] = routes.flatMap(([op, route, detail]) => {
  const read = groupDirectoryReads.find(entry => entry.transport.id === op);
  if (!read || read.transport.operationId !== route) throw new Error("Unexpected group directory source");
  const { id: transportId, operationId, ...descriptor } = read.transport;
  const reason = "Both versions allow GroupMember.Read.All for this group GET. Verify direct membership on both sides of each request. " + detail;
  return [
    { ...descriptor, transportId, sourceId: "v1.0:" + operationId, kind: "selected" as const, reason },
    { ...descriptor, transportId, sourceId: "beta:" + operationId, version: "beta", kind: "alternate" as const, reason },
  ];
});
