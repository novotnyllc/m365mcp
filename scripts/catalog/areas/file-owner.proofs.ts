import { sharingStatus } from "./file-sharing.proofs.ts";
import { ownSelectors } from "./file-selectors.proofs.ts";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { metricReads } from "../../../packages/graph/src/reads/file-selectors.ts";
import { ownerReads } from "../../../packages/graph/src/reads/file-owner.ts";
import type { Resolution, Transport } from "../resolution.ts";
import type { sharedMailEvidence } from "../resolution-shared-mail.ts";
import { verifyWorkbookChain } from "../resolution-workbook.ts";

// The ordered pin includes the distinct selector, version, role, producer
// chain, hidden verification fields and content path for each reviewed route.
const wires = ownerReads.map(read => read.transport);
assert.equal(createHash("sha256").update(JSON.stringify(wires)).digest("hex"),
  "374de5ebda931afc86af9e939a7472085035c4c9a54594c48fd37df9b7cea957", "review owner file evidence");
const id = (t: Transport) => t.operationId.startsWith(t.version + ":") ? t.operationId : t.version + ":" + t.operationId;
const path = (t: Transport) => t.operationId.startsWith(t.version + ":") ? t.path.replace(/\{[\w-]+\}/g, "{}") : t.path;

// The two service times and the two fixed windows have different meanings.
// Keep each version and its output independent, with no alternate promotion.
const metrics = metricReads.map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(metrics)).digest("hex"),
  "91c688bd88ca42522e13868d749e980c42dc7b229a34469ed8f0f85795de49a7", "review drive metrics");
export const metricProofs: readonly Resolution[] = metrics.map(t => ({
  ...t, path: path(t), transportId: t.id, sourceId: id(t), kind: id(t) === t.operationId ? "omission" : "selected",
  reason: t.paging === "page" ? "Use the documented queryless selector. Return only activity or service recording times." :
    "Verify the selected business file before and after the read. Project access counts for only the requested window or pair.",
}));

export const ownerEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const wire = wires.find(w => w.id === t.id) ?? ownSelectors.find(w => w.id === t.id) ?? metrics.find(w => w.id === t.id);
  assert.deepEqual(t, wire, "unverified owned file contract");
  assert(wire && source.topic === "Files" && source.id === id(wire) && source.path === path(wire) &&
    source.method === "GET" && t.scope === "Files.Read" && t.authority === t.id);
  const p = JSON.parse(t.preconditions);
  if (p.consumes?.driveItemId?.kind === "files.sharing.item") {
    const status = registry.get(sharingStatus.transportId);
    assert(status?.preconditions === sharingStatus.preconditions && status.authority === sharingStatus.authority &&
      status.operationId === "drives.GetItems" && status.scope === "Files.Read", "missing owned-file status proof");
    if (p.consumes.permissionId) {
      const list = registry.get(p.consumes.permissionId.from[0]);
      const expected = wire.target === "drives" ? "/me/drive/items/{driveItem-id}/permissions" :
        wire.path.replace(/\/\{permission-id\}$/, "");
      assert(list?.path === expected &&
        JSON.parse(list.preconditions).produces?.kind === p.consumes.permissionId.kind, "missing roles issuer");
    }
  } else if (p.consumes?.driveItemId) verifyWorkbookChain(t, registry, "fileEvidence");
  else if (p.consumes) {
    const parent = registry.get("files.drives.list");
    assert(parent?.operationId === "me.ListDrives" && parent.scope === "Files.Read" &&
      JSON.parse(parent.preconditions).ownDrive, "missing owner drive issuer");
  }
  if (p.consumes?.rootId) {
    const root = registry.get("files.drive.root.get");
    assert(root?.operationId === "v1.0:api/driveitem-get.md#GET /me/drive/root" && root.scope === "Files.Read" &&
      JSON.parse(root.preconditions).rootEvidence, "missing selected default drive root");
  }
  const issuer = p.consumes?.versionId?.from[0];
  if (issuer) {
    const list = registry.get(issuer);
    assert(list?.path === t.path.replace(/\/\{driveItemVersion-id\}$/, "") &&
      JSON.parse(list.preconditions).produces?.kind === p.consumes.versionId.kind, "incorrect version issuer");
  }
  const probe = p.ownerFile.helper;
  if (!probe) return;
  const key = probe.operationId.startsWith("v1.0:") ? probe.operationId : "v1.0:" + probe.operationId;
  const entry = lookup(key);
  const row = entry?.source;
  assert(entry?.group.status === "review" && entry.group.effect === "read" && row && row.id === key &&
    row.topic === "Files" && row.version === "v1.0" && row.method === "GET" &&
    row.path === (row.kind === "documentation" ? probe.path.replace(/\{[\w-]+\}/g, "{}") : probe.path) &&
    (row.kind === "documentation" ? row.documentation === "driveitem-get" : row.documentation.includes("driveitem-get")) &&
    row.scopes.includes("Files.Read") && pages.get("v1.0:api/driveitem-get.md")?.includes("Files.Read"),
  "missing owner file probe");
  return [key];
};

export const ownerProofs: readonly Resolution[] = wires.flatMap((t): Resolution[] => {
  const primary = { ...t, path: path(t), transportId: t.id, sourceId: id(t),
    kind: t.operationId.startsWith("beta:") ? "omission" as const : "selected" as const,
    reason: t.target === "drives" ? "Use an existing owner drive receipt, never a provision-on-access user lookup." :
      "Use only the signed-in identity and check business drive ownership. Implicit item paths require a matching sealed listing." };
  // No stable contentStream page. The stable GetDrive row is documented
  // for storage containers only, not this owner-drive permission.
  if (t.documentation === "driveitem-get-contentstream" || t.documentation === "drive-get") return [primary];
  return [primary, { ...primary, kind: "alternate", version: "v1.0", sourceId: primary.sourceId.replace(/^beta:/, "v1.0:"),
    reason: "Both pages document the same Files.Read selector and output. Keep the reviewed beta binding without fallback." }];
});

export function ownerAlternates(reviewed: readonly Resolution[]): Resolution[] {
  return reviewed.flatMap((entry): Resolution[] => {
    if (entry.kind === "excluded" || !["v1.0:me.ListDrives", "v1.0:drives.GetItemsContent",
      "v1.0:api/driveitem-get.md#GET /drives/{}/root:/{}"].includes(entry.sourceId)) return [];
    return [{ ...entry, sourceId: entry.sourceId.replace(/^v1\.0:/, "beta:"), kind: "alternate", version: "beta",
      reason: "Both versions document the same Files.Read selector and behavior. Preserve the original stable authority and its limits." }];
  });
}
