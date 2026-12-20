import { librarySelectors, ownSelectors } from "./areas/file-selectors.proofs.ts";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { defaultItemReads, libraryHistoryReads } from "../../packages/graph/src/reads/file-locations.ts";
import { sharingRoles, sharingStatus } from "./areas/file-sharing.proofs.ts";
import type { Resolution, SiblingProof } from "./resolution.ts";
import type { sharedMailEvidence } from "./resolution-shared-mail.ts";

export const libraryRoot = "v1.0:resources/onedrive.md#GET /drives/{}/root/children";
const locations = [
  { name: "teams", key: "teamId", kind: "teams.team", from: "teams.joined", producers: ["files.teams.libraries"],
    operationId: "me.ListJoinedTeams", path: "/me/joinedTeams", documentation: "user-list-joinedteams", scope: "Team.ReadBasic.All" },
  { name: "shared", key: "groupId", kind: "mail.group", from: "mail.groups.memberships", producers: ["files.shared.library"],
    operationId: "me.ListMemberOf", path: "/me/memberOf", documentation: "user-list-memberof", scope: "GroupMember.Read.All" },
  { name: "sharepoint", key: "siteId", kind: "sharepoint.site", from: "sharepoint.sites.get",
    producers: ["files.sharepoint.libraries", "files.sharepoint.default"],
    operationId: "sites.site.GetSite", path: "/sites/{site-id}", documentation: "site-get", scope: "Sites.Read.All" },
];

export function librarySources(team: string, list: string, get: string) {
  assert(team.includes("The group has the same ID as the team - for example, `/groups/{id}/team` is the same as `/teams/{id}`."),
    "review team and group identity");
  for (const parent of ["groups/{groupId}", "sites/{siteId}"]) {
    const path = "GET /" + parent + "/drive";
    assert(list.split("\n").includes(path + "s") && get.split("\n").includes(path), "review document library selectors");
  }
}

const item = "v1.0:drives.GetItems", children = "v1.0:drives.items.ListChildren";
export const libraryAnchors = new Set([libraryRoot, item, children]);

// Separate from the runtime declarations. A shared path grants no common
// authority. Drive and entry proofs both require the original parent selector.
export function navigationProofs(action: "browse" | "children" | "get"): SiblingProof[] {
  const browse = action === "browse", detail = action === "get";
  const sourceId = browse ? libraryRoot : detail ? item : children;
  const consumer = browse ? libraryRoot : sourceId.slice(5);
  return locations.map(({ name, key, kind, from, producers, operationId, path, documentation, scope }) => {
    const base = "files." + name + ".";
    const authority = base + action;
    return {
      sourceId, transportId: authority, authority, kind: browse ? "omission" : "selected",
      reason: "Read metadata in the library bound to " + key + ". Retain the library stamp and verify the immediate parent, item identity and folder path.",
      version: "v1.0", method: "GET", effect: "read", target: "drives", scope: "Files.Read",
      path: browse ? "/drives/{}/root/children" : "/drives/{drive-id}/items/{driveItem-id}" + (detail ? "" : "/children"),
      documentation: detail ? "driveitem-get" : "driveitem-list-children", paging: detail ? "single" : "page",
      projection: JSON.stringify({ id: "driveItemId", name: "string", size: "number", lastModifiedDateTime: { nullable: "string" },
        folder: { optional: { childCount: "number" } }, ...(detail && { createdDateTime: "string" }) }),
      preconditions: JSON.stringify({
        args: { [key]: name === "sharepoint" ? "siteId" : "guid", driveId: "driveId", ...(!browse && { driveItemId: "driveItemId" }) },
        ids: { "drive-id": "driveId", ...(!browse && { "driveItem-id": "driveItemId" }) },
        ...(!detail && { produces: { field: "id", kind: base + "entry" } }),
        consumes: { [key]: { kind, from: [from] }, driveId: { kind: base + "library", from: producers, parents: [key] },
          ...(!browse && { driveItemId: { kind: base + "entry", from: [base + "browse", base + "children"], parents: [key, "driveId"] } }) },
        library: name, librarySelect: ["sharepointIds", "deleted", "malware", "file", "root", "package", "pendingOperations", "specialFolder", "bundle"],
        ...(name !== "sharepoint" && { libraryHelpers: [{ operationId, method: "GET", version: "v1.0", path, documentation,
          scope, authority: from, body: null, ...(name === "shared" && { select: ["id", "groupTypes"], top: 999 }), consumer }] }),
        localItem: true, matchArgs: { "parentReference.driveId": "driveId", ...(action === "children" && { "parentReference.id": "driveItemId" }) },
      }),
    };
  });
}
const navigation = [...navigationProofs("browse"), ...navigationProofs("children"), ...navigationProofs("get")];

// These documented aliases omit the drive slot. Pin the complete transport,
// including the default-only drive issuer, entry lineage and membership probe.
const defaults = [...defaultItemReads, ...libraryHistoryReads].map(read => read.transport);
assert.equal(createHash("sha256").update(JSON.stringify(defaults)).digest("hex"),
  "f495db50ee72ea6045720169f78df949f6cf9b445c5caae662e66d08f1cdfbe3", "review default library aliases");
export const defaultProofs = defaults.flatMap((wire): Resolution[] => {
  const proof = { ...wire, path: wire.path.replace(/\{[\w-]+\}/g, "{}"), sourceId: wire.operationId,
    transportId: wire.id, reason: "Verify the selected default library, location and listed entry. Release metadata only." };
  return [{ ...proof, kind: "omission" }, { ...proof, kind: "alternate", version: "v1.0",
    sourceId: wire.operationId.replace(/^beta:/, "v1.0:"),
    reason: "The two versions document the same default-library selector with Files.Read. Use only the beta transport." }];
});

export function libraryPair(first: Exclude<Resolution, {kind: "excluded"}>, second: SiblingProof) {
  const root = first.sourceId === libraryRoot;
  const sharing = second.transportId === sharingStatus.transportId;
  if (sharing) assert.deepEqual(second, sharingStatus, "unreviewed item sharing proof");
  const home = root ? "files.drive.root.children.list" : first.sourceId === item ? "files.drive.item.get" : "files.drive.item.children.list";
  assert(libraryAnchors.has(first.sourceId) && first.kind === (root ? "omission" : "selected") && first.transportId === home &&
    first.authority === home && second.authority === second.transportId && second.sourceId === first.sourceId &&
    second.kind === first.kind && first.scope === "Files.Read" && second.scope === first.scope &&
    (sharing || root && locations.some(l => second.transportId === "files." + l.name + ".root") ||
      navigation.some(p => p.sourceId === first.sourceId && p.authority === second.authority)), "invalid library sibling");
}

// Direct group membership, current joined-team membership and a protected site
// are different prerequisites even when two drives happen to share an ID.
export const libraryEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const p = JSON.parse(t.preconditions);
  const sharing = [sharingStatus, sharingRoles].find(proof => proof.transportId === t.id);
  if (sharing) {
    assert(source.id === sharing.sourceId && t.authority === t.id);
    for (const key of ["method", "effect", "scope", "target", "path", "version", "documentation", "projection",
      "paging", "preconditions"] as const) assert.equal(t[key], sharing[key], "sharing " + key);
    if (sharing === sharingRoles) {
      const parent = registry.get(sharingStatus.transportId);
      assert(parent?.preconditions === sharingStatus.preconditions && parent.authority === sharingStatus.authority,
        "missing sharing status probe");
      return [sharingStatus.sourceId];
    }
    return;
  }
  assert(!p.sharingHelper && !p.sharingSelect && p.produces?.kind !== "files.sharing.item" &&
    (p.consumes?.driveItemId?.kind !== "files.sharing.item" || ownSelectors.some(w => w.id === t.id && w.preconditions === t.preconditions)),
  "unexpected sharing proof");
  const alias = defaults.find(w => w.id === t.id) ?? librarySelectors.find(w => w.id === t.id);
  const nav = navigation.find(n => n.authority === t.id);
  const location = locations.find(l => (alias ?? nav)?.authority.startsWith("files." + l.name + ".") || t.id === "files." + l.name + ".root" || l.producers.includes(t.id));
  if (!location) {
    if (source.id === libraryRoot) {
      assert(t.id === "files.drive.root.children.list" && p.fileEvidence && p.localItem, "unverified drive root");
      assert.deepEqual(p.consumes, { driveId: { kind: "files.drive", from: ["files.drives.list"] } });
    }
    const reserved = (kind: unknown) => locations.some(l => ["library", "entry", "default.version", "default.permission"].some(suffix => kind === "files." + l.name + "." + suffix));
    assert(!p.library && !p.libraryHistory && !p.librarySelect && !p.libraryHelpers && !reserved(p.produces?.kind) &&
      !Object.values<{kind?: string}>(p.consumes ?? {}).some(rule => reserved(rule.kind)), "unexpected library reference");
    return;
  }
  const { name, key, kind, from, producers, operationId, path, documentation, scope } = location;
  const root = t.id === "files." + name + ".root";
  const site = name === "sharepoint";
  const list = t.id.endsWith(".libraries");
  const target = site ? "sites" : "groups";
  const slot = site ? "site-id" : "group-id";
  const op = root ? libraryRoot : target + (list ? ".ListDrives" : ".GetDrive");
  if (!nav && !alias) assert(t.operationId === op && source.id === (root ? libraryRoot : "beta:" + op) && t.authority === t.id &&
    t.method === "GET" && t.effect === "read" && t.scope === "Files.Read" && t.version === (root ? "v1.0" : "beta") &&
    t.path === (root ? "/drives/{drive-id}/root/children" : "/" + target + "/{" + slot + "}/" + (list ? "drives" : "drive")) &&
    t.target === (root ? "drives" : target) && t.paging === (list || root ? "page" : "single") &&
    t.documentation === (root ? "driveitem-list-children" : list ? "drive-list" : "drive-get"), "invalid library route");
  const issuer = registry.get(from);
  assert(issuer?.authority === from && issuer.scope === scope && issuer.method === "GET" && issuer.version === "v1.0" &&
    issuer.path === path && issuer.operationId === operationId && issuer.documentation === documentation &&
    JSON.parse(issuer.preconditions).produces?.kind === kind, "missing library parent");
  const parent = "v1.0:" + operationId;
  const evidence = lookup(parent);
  const page = "v1.0:api/" + documentation + ".md";
  assert(evidence?.group.status === "review" && evidence.group.effect === "read" && evidence.source.kind === "operation" &&
    evidence.source.id === parent && evidence.source.path === path && evidence.source.method === "GET" &&
    evidence.source.documentation.includes(documentation) && evidence.source.scopes.includes(scope) &&
    (pages.get(page + "#" + parent) ?? pages.get(page))?.includes(scope), "missing library parent permission");
  const library = "files." + name + ".library";
  if (alias) {
    assert.deepEqual(t, alias, "unreviewed default library");
    assert(source.kind === "documentation" && source.topic === "Files" && source.id === t.operationId &&
      source.path === t.path.replace(/\{[\w-]+\}/g, "{}"), "incorrect default library evidence");
    const drive = registry.get(site ? "files.sharepoint.default" : "files.shared.library");
    assert(drive?.operationId === target + ".GetDrive" && JSON.parse(drive.preconditions).produces?.kind === library,
      "missing default library issuer");
    for (const id of p.consumes.driveItemId?.from ?? []) {
      const entry = registry.get(id);
      assert(entry && entry.preconditions === navigation.find(n => n.authority === id)?.preconditions,
        "missing listed entry issuer");
    }
    const helpers = site ? [] : [parent];
    if (p.libraryHistory) {
      const h = p.libraryHistory;
      const expected = h.delta || h.lookup ? drive : registry.get("files." + name + ".default.get");
      assert(expected?.operationId === h.operationId && expected?.scope === "Files.Read" &&
        expected.path === h.path && expected.version === "beta" && expected.documentation === h.documentation &&
        h.authority === t.id && h.consumer === source.id, "missing library history probe");
      helpers.push(h.delta || h.lookup ? "beta:" + h.operationId : h.operationId);
      if (p.consumes.permissionId) {
        const list = registry.get(p.consumes.permissionId.from[0]);
        assert(list && JSON.parse(list.preconditions).produces?.kind === p.consumes.permissionId.kind &&
          list.path + "/{permission-id}" === t.path, "missing library role issuer");
      }
      if (p.consumes.versionId) {
        const previous = registry.get(p.consumes.versionId.from[0]);
        assert(previous && JSON.parse(previous.preconditions).produces?.kind === p.consumes.versionId.kind &&
          previous.path + "/{driveItemVersion-id}" === t.path, "missing library version issuer");
      }
    }
    return helpers;
  }
  if (root || nav) for (const id of producers) {
    const producer = registry.get(id);
    assert(producer && JSON.parse(producer.preconditions).produces?.kind === library, "missing location-bound drive producer");
  }
  if (nav) {
    assert(source.id === nav.sourceId && t.authority === nav.authority && t.version === nav.version &&
      t.method === nav.method && t.effect === nav.effect && t.scope === nav.scope && t.target === nav.target &&
      t.paging === nav.paging && t.documentation === nav.documentation && t.projection === nav.projection &&
      t.preconditions === nav.preconditions && t.path === (source.id === libraryRoot ? "/drives/{drive-id}/root/children" : nav.path),
    "invalid library navigation");
    const betaId = source.id.replace(/^v1[.]0:/, "beta:");
    const beta = lookup(betaId);
    const betaPage = "beta:api/" + nav.documentation + ".md";
    assert(beta?.group.status === "review" && beta.group.effect === "read" && beta.source.kind === source.kind &&
      beta.source.path === source.path && beta.source.id === betaId && beta.source.method === "GET" &&
      beta.source.scopes.includes(nav.scope) && (pages.get(betaPage + "#" + betaId) ?? pages.get(betaPage))?.includes(nav.scope),
    "missing beta library evidence");
    if (source.kind === "operation") {
      assert(beta.source.kind === "operation" && beta.source.documentation.includes(nav.documentation) &&
        beta.source.operationId === source.operationId && source.parameters.includes("$select"));
      assert.deepEqual(beta.source.parameters, source.parameters, "different library selectors");
      for (const id of p.consumes.driveItemId.from) {
        assert(JSON.parse(registry.get(id)?.preconditions ?? "{}").produces?.kind === p.consumes.driveItemId.kind,
          "missing library entry producer");
      }
    }
    return site ? [] : [parent];
  }
  assert.deepEqual(JSON.parse(t.projection), root
    ? { name: "string", size: "number", lastModifiedDateTime: { nullable: "string" } }
    : { id: "driveId", name: "string", driveType: "string" });
  assert.deepEqual(p, {
    library: name, librarySelect: root ? ["sharepointIds", "deleted", "malware"] : ["sharepointIds"],
    args: { [key]: site ? "siteId" : "guid", ...(root && { driveId: "driveId" }) },
    ids: root ? { "drive-id": "driveId" } : { [slot]: key },
    consumes: { [key]: { kind, from: [from] }, ...(root && { driveId: { kind: library, from: producers, parents: [key] } }) },
    ...(root ? { localItem: true, matchArgs: { "parentReference.driveId": "driveId" } } : { produces: { field: "id", kind: library } }),
    ...(!site && { libraryHelpers: [{ operationId, path, method: "GET", version: "v1.0", documentation,
      scope, authority: from, body: null, consumer: op, ...(name === "shared" && { select: ["id", "groupTypes"], top: 999 }) }] }),
  });
  return site ? [] : [parent];
};
