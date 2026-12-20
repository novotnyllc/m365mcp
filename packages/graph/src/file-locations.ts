import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { groupMembershipProbe } from "./group-mail.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const parents = {
  teams: { key: "teamId", type: "guid", kind: "teams.team", from: ["teams.joined"], producers: ["files.teams.libraries"] },
  shared: { key: "groupId", type: "guid", kind: "mail.group", from: ["mail.groups.memberships"], producers: ["files.shared.library"] },
  sharepoint: { key: "siteId", type: "siteId", kind: "sharepoint.site", from: ["sharepoint.sites.get"],
    producers: ["files.sharepoint.libraries", "files.sharepoint.default"] },
} as const;
export type Library = keyof typeof parents;
const producers = {
  "files.teams.libraries": "teams",
  "files.shared.library": "shared",
  "files.sharepoint.libraries": "sharepoint",
  "files.sharepoint.default": "sharepoint",
} as const;
const get = { method: "GET", revision: "1", effect: "read", scope: "Files.Read" } as const;

function location(library: Library) {
  const { key, type, kind, from } = parents[library];
  return { ...get, topic: "files." + library, library, args: { [key]: type }, consumes: { [key]: { kind, from } } };
}

function producer(op: keyof typeof producers) {
  const library = producers[op];
  const site = library === "sharepoint";
  const target = site ? "sites" : "groups";
  const slot = site ? "site-id" : "group-id";
  const list = op.endsWith(".libraries");
  return {
    ...location(library), op, version: "beta", target, ids: { [slot]: parents[library].key },
    path: "/" + target + "/{" + slot + "}/" + (list ? "drives" : "drive"),
    operationId: target + (list ? ".ListDrives" : ".GetDrive"), documentation: list ? "drive-list" : "drive-get",
    paging: list ? "page" : "single", fields: { id: "driveId", name: "string", driveType: "string" },
    produces: { field: "id", kind: "files." + library + ".library" },
  } as const;
}

function children(library: Library) {
  const base = location(library);
  const { key, producers } = parents[library];
  return {
    ...base, op: "files." + library + ".root", version: "v1.0", target: "drives", paging: "page",
    operationId: "v1.0:resources/onedrive.md#GET /drives/{}/root/children", documentation: "driveitem-list-children",
    path: "/drives/{drive-id}/root/children", ids: { "drive-id": "driveId" }, args: { ...base.args, driveId: "driveId" },
    consumes: { ...base.consumes, driveId: { kind: "files." + library + ".library", from: producers, parents: [key] } },
    localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
    fields: { name: "string", size: "number", lastModifiedDateTime: { nullable: "string" } },
  } as const;
}

const pins = [producer("files.teams.libraries"), producer("files.shared.library"),
  producer("files.sharepoint.libraries"), producer("files.sharepoint.default"),
  children("teams"), children("shared"), children("sharepoint")] as const;

export function librarySpecs() { return structuredClone(pins); }

function joined(consumer: string) {
  const helper = { operationId: "me.ListJoinedTeams", method: "GET", version: "v1.0", path: "/me/joinedTeams",
    documentation: "user-list-joinedteams", scope: "Team.ReadBasic.All", authority: "teams.joined", body: null, consumer };
  return {
    helpers: [helper],
    async probe(args: Record<string, unknown>, get: (url: string) => Promise<Record<string, unknown>>) {
      const data = await get("https://graph.microsoft.com/v1.0/me/joinedTeams");
      if (!Array.isArray(data.value) || data.value.length > 999) throw new GraphError("provider_error");
      const found = data.value.filter(row => object(row) && row.id === args.teamId);
      if (found.length !== 1 || !object(found[0]) || typeof found[0].tenantId !== "string" ||
          found[0].tenantId.toLowerCase() !== args.tenant) throw new GraphError("unavailable");
      return String(args.teamId);
    },
  };
}

export function libraryPolicy(spec: ReadSpec, bound: Set<string>) {
  const pin = pins.find(item => item.op === spec.op);
  const kind = /^files\.(teams|shared|sharepoint)\.library$/;
  if (!pin && !("library" in spec) && !kind.test(spec.produces?.kind ?? "") &&
      !Object.values(spec.consumes ?? {}).some(rule => kind.test(rule.kind)) &&
      !/^\/(?:sites|groups)\/[^/]+\/drives?$/i.test(spec.path)) return;
  const { label: _label, description: _description, example: _example, terms: _terms, source: _source, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid library contract");
  }
  const { library, operationId } = pin;
  const root = pin.target === "drives";
  const { key, from: [authority] } = parents[library];
  if (root) bound.add(key);
  const membership = library === "shared" ? groupMembershipProbe(operationId) :
    library === "teams" ? joined(operationId) : undefined;
  return { library, root, key, authority, membership, select: root ? ["sharepointIds", "deleted", "malware"] : ["sharepointIds"] };
}

function guid(value: unknown) {
  const parsed = identifiers.guid.safeParse(value);
  if (!parsed.success || /^0{8}-0{4}-0{4}-0{4}-0{12}$/.test(parsed.data)) throw new GraphError("provider_error");
  return parsed.data.toLowerCase();
}

// Reconstruct the same seal from each child. The provider route proves which
// team, group or site was queried. The seal prevents a different library, web
// or site from being substituted on a later page, even under the same drive ID.
export function libraryStamp(policy: NonNullable<ReturnType<typeof libraryPolicy>>, row: unknown,
  args: Record<string, unknown>, tid: string) {
  if (!object(row) || !object(row.sharepointIds) || row.remoteItem != null || row.system != null ||
      row.deleted != null || row.malware != null) throw new GraphError("provider_error");
  const ids = row.sharepointIds;
  const site = guid(ids.siteId), web = guid(ids.webId), list = guid(ids.listId);
  const tenant = guid(ids.tenantId);
  const drive = policy.root ? args.driveId : row.id;
  if (tenant !== guid(tid) || !identifiers.driveId.safeParse(drive).success ||
      policy.library === "sharepoint" && !String(args.siteId).toLowerCase().endsWith("," + site + "," + web)) {
    throw new GraphError("provider_error");
  }
  if (policy.root) {
    const parent = row.parentReference;
    const expectedSite = "," + site + "," + web;
    function sameSite(value: unknown) {
      if (typeof value !== "string") return false;
      const name = value.toLowerCase();
      return name === site || identifiers.siteId.safeParse(name).success && name.endsWith(expectedSite) &&
        (policy.library !== "sharepoint" || name === String(args.siteId).toLowerCase());
    }
    if (!object(parent) || parent.driveId !== drive || parent.shareId != null ||
        parent.driveType !== "documentLibrary" || !identifiers.driveItemId.safeParse(parent.id).success ||
        parent.path !== "/drives/" + drive + "/root:" || !Number.isSafeInteger(row.size) || Number(row.size) < 0 ||
        parent.siteId != null && !sameSite(parent.siteId)) {
      throw new GraphError("provider_error");
    }
    const nested = parent.sharepointIds;
    if (nested != null && (!object(nested) || nested.tenantId != null && guid(nested.tenantId) !== tenant ||
        nested.siteId != null && guid(nested.siteId) !== site || nested.webId != null && guid(nested.webId) !== web ||
        nested.listId != null && guid(nested.listId) !== list)) throw new GraphError("provider_error");
  } else if (row.driveType !== "documentLibrary") throw new GraphError("provider_error");
  return createHash("sha256").update(JSON.stringify([policy.library, args[policy.key], drive, tenant, site, web, list])).digest("base64url");
}
