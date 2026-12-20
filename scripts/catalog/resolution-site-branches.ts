import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Resolution, SiblingProof, Transport } from "./resolution.ts";

const prefix = "sharepoint.taxonomy.";
// The digest pins every selector, issuer and allowed field independently of
// the stable first-level summaries. No alternate inherits a sibling grant.
export const siteBranches = new Map([
  ["v1.0:sites.termStore.sets.terms.ListChildren", ["children", "branch", "524508014c7768f15236c8a87b5a23930fa2ad6552165af802f292739ea247f7"]],
  ["v1.0:sites.termStore.sets.GetTerms", ["term", "descendant", "6bdde9d59bdad5f7c67133197f09f8d0a655946b8822722348708f5911b294cf"]],
  ["v1.0:sites.termStore.sets.terms.ListRelations", ["termRelations", "branchRelations", "90aaf57a26931bc0b8618ad0e74e2e86f8d26bcedaefd1a9195b606f9d4db0d1"]],
]);

export function siteBranchPair(primary: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof, t?: Transport) {
  const entry = siteBranches.get(primary.sourceId);
  assert(entry && t && primary.kind === "selected" && second.kind === primary.kind && second.sourceId === primary.sourceId &&
    primary.transportId === prefix + entry[0] && primary.authority === primary.transportId &&
    second.transportId === prefix + entry[1] && t.id === second.authority && second.authority === second.transportId &&
    createHash("sha256").update(JSON.stringify(t)).digest("hex") === entry[2], "unexpected site term branch");
  for (const key of ["scope", "method", "version", "target", "effect", "documentation", "path", "paging"] as const) {
    assert(primary[key] === t[key] && second[key] === t[key], "different site term " + key);
  }
  assert(t.preconditions === second.preconditions && t.projection === second.projection, "different site term evidence");
}
