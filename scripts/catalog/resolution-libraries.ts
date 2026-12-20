import assert from "node:assert/strict";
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

export function libraryPair(first: Exclude<Resolution, {kind: "excluded"}>, second: SiblingProof) {
  assert(first.sourceId === libraryRoot && first.kind === "omission" && first.transportId === "files.drive.root.children.list" &&
    first.authority === first.transportId && second.authority === second.transportId && second.sourceId === libraryRoot &&
    second.kind === "omission" && first.scope === "Files.Read" && second.scope === first.scope &&
    locations.some(l => second.transportId === "files." + l.name + ".root"), "invalid library root sibling");
}

// Direct group membership, current joined-team membership and a protected site
// are different prerequisites even when two drives happen to share an ID.
export const libraryEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const p = JSON.parse(t.preconditions);
  const location = locations.find(l => t.id === "files." + l.name + ".root" || l.producers.includes(t.id));
  if (!location) {
    if (source.id === libraryRoot) {
      assert(t.id === "files.drive.root.children.list" && p.fileEvidence && p.localItem, "unverified drive root");
      assert.deepEqual(p.consumes, { driveId: { kind: "files.drive", from: ["files.drives.list"] } });
    }
    const reserved = (kind: unknown) => locations.some(l => kind === "files." + l.name + ".library");
    assert(!p.library && !p.librarySelect && !p.libraryHelpers && !reserved(p.produces?.kind) &&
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
  assert(t.operationId === op && source.id === (root ? libraryRoot : "beta:" + op) && t.authority === t.id &&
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
  if (root) for (const id of producers) {
    const producer = registry.get(id);
    assert(producer && JSON.parse(producer.preconditions).produces?.kind === library, "missing location-bound drive producer");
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
