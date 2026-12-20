import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { checkLookup, lookups, lookupSelect, roleSelectors, type Lookup } from "./file-selectors.ts";
import { driveDeltaSelect } from "./file-delta.ts";
import { groupMembershipProbe } from "./group-mail.ts";
import { GraphError, object } from "./mail.ts";
import { breadcrumb, folderName } from "./file-evidence.ts";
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

export type Navigation = "browse" | "children" | "get";

function navigation(library: Library, action: Navigation) {
  const base = children(library);
  const prefix = base.topic + ".";
  const item = action !== "browse";
  const detail = action === "get";
  return {
    ...base, op: prefix + action, paging: detail ? "single" : "page",
    operationId: !item ? base.operationId : detail ? "drives.GetItems" : "drives.items.ListChildren",
    documentation: detail ? "driveitem-get" : base.documentation,
    path: !item ? base.path : "/drives/{drive-id}/items/{driveItem-id}" + (detail ? "" : "/children"),
    args: { ...base.args, ...(item && { driveItemId: "driveItemId" as const }) },
    ids: { ...base.ids, ...(item && { "driveItem-id": "driveItemId" }) },
    consumes: { ...base.consumes, ...(item && { driveItemId: { kind: prefix + "entry",
      from: [prefix + "browse", prefix + "children"], parents: [parents[library].key, "driveId"] } }) },
    ...(!detail && { produces: { field: "id", kind: prefix + "entry" } }),
    matchArgs: { ...base.matchArgs, ...(action === "children" && { "parentReference.id": "driveItemId" }) },
    fields: { id: "driveItemId", ...base.fields, folder: { optional: { childCount: "number" } },
      ...(detail && { createdDateTime: "string" as const }) },
  } as const;
}
const navigationPins = (["teams", "shared", "sharepoint"] as const).flatMap(library =>
  (["browse", "children", "get"] as const).map(action => navigation(library, action)));
export function navigationSpecs() { return structuredClone(navigationPins); }

// Default-library aliases omit the drive ID. Keep its sealed proof and
// require the default issuer even when another library has the same raw ID.
function defaultItem(library: "shared" | "sharepoint", action: "children" | "get") {
  const { produces: _produces, ...item } = navigation(library, action);
  const { id: _id, ...metadata } = item.fields;
  const issuer = producer(library === "shared" ? "files.shared.library" : "files.sharepoint.default");
  const path = issuer.path + "/items/{driveItem-id}" + (action === "children" ? "/children" : "");
  return {
    ...item, op: item.topic + ".default." + action, version: "beta", target: issuer.target, path,
    ids: { ...issuer.ids, "driveItem-id": "driveItemId" },
    operationId: "beta:api/" + item.documentation + ".md#GET " + path.replace(/\{[\w-]+\}/g, "{}"),
    consumes: { ...item.consumes, driveId: { ...item.consumes.driveId, from: [issuer.op] } },
    ...(action === "children" && { pagingKey: "$skipToken" as const }),
    fields: action === "get" ? item.fields : metadata,
  } as const;
}
const defaults = (["shared", "sharepoint"] as const).flatMap(library =>
  (["children", "get"] as const).map(action => defaultItem(library, action)));
export function defaultSpecs() { return structuredClone(defaults); }

type HistoryWire = Omit<Extract<ReadSpec, { method: "GET" }>, "label" | "description" | "example" | "terms" | "source"> &
  { library: Library };
const documented = (page: string, path: string) => "beta:api/" + page + ".md#GET " + path.replace(/\{[\w-]+\}/g, "{}");
function historySpecs(library: "shared" | "sharepoint"): HistoryWire[] {
  const file = defaultItem(library, "get");
  const issuer = producer(library === "shared" ? "files.shared.library" : "files.sharepoint.default");
  const base = { ...location(library), version: "beta", target: issuer.target, paging: "page" } as const;
  const prefix = file.topic + ".default.";
  const versions = file.path + "/versions";
  const detail = versions + "/{driveItemVersion-id}";
  const delta = issuer.path + "/root/delta";
  const common = { ...base, ids: file.ids, args: file.args, consumes: file.consumes,
    skipSelect: true, fields: { id: "versionId", size: "number", lastModifiedDateTime: "string" } } as const;
  return [
    { ...common, op: prefix + "versions", path: versions, documentation: "driveitem-list-versions",
      operationId: documented("driveitem-list-versions", versions), skipTop: true, produces: { field: "id", kind: prefix + "version" } },
    { ...common, op: prefix + "version", path: detail, documentation: "driveitemversion-get", paging: "single",
      operationId: documented("driveitemversion-get", detail), args: { ...file.args, versionId: "versionId" },
      ids: { ...file.ids, "driveItemVersion-id": "versionId" },
      consumes: { ...file.consumes, versionId: { kind: prefix + "version", from: [prefix + "versions"],
        parents: [parents[library].key, "driveId", "driveItemId"] } } },
    { ...base, op: prefix + "delta", path: delta, documentation: "driveitem-delta", operationId: documented("driveitem-delta", delta),
      ids: issuer.ids, args: { ...base.args, driveId: "driveId" }, consumes: { ...base.consumes, driveId: file.consumes.driveId },
      fields: { marker: "string", removed: "boolean", name: { nullable: "string" } } },
  ];
}
const historyPins = [...historySpecs("shared"), ...historySpecs("sharepoint")];
const lookupPins: HistoryWire[] = historyPins.filter(s => s.documentation === "driveitem-delta").flatMap(lookups);
const rolePins: HistoryWire[] = (["shared", "sharepoint"] as const).flatMap(library => {
  const { localItem: _item, matchArgs: _args, ...file } = defaultItem(library, "get");
  return roleSelectors(file);
});
export function libraryRoleSpecs() { return structuredClone(rolePins); }
export function libraryLookupSpecs() { return structuredClone(lookupPins); }
export function libraryHistorySpecs() { return structuredClone(historyPins); }

function historyProbe(spec: HistoryWire) {
  const delta = spec.documentation === "driveitem-delta";
  const lookup: Lookup | undefined = spec.documentation === "driveitem-search" ? "search" :
    spec.documentation === "driveitem-get" ? "byName" : undefined;
  const roles = spec.documentation === "driveitem-list-permissions" || spec.documentation === "permission-get";
  const parent = delta || lookup ? producer(spec.library === "shared" ? "files.shared.library" : "files.sharepoint.default") :
    defaultItem(spec.library === "shared" ? "shared" : "sharepoint", "get");
  return { delta, lookup, ...(roles && { roles: true }), ...(delta && { marker: "series-v1" }), version: parent.version, method: parent.method, path: parent.path, operationId: parent.operationId,
    documentation: parent.documentation, scope: parent.scope, authority: spec.op, consumer: spec.operationId,
    select: delta || lookup ? ["id", "driveType", "sharepointIds"] : ["id", "name", "size", "folder", "parentReference", "remoteItem",
      "sharepointIds", "deleted", "malware", "file", "root", "package", "pendingOperations", "specialFolder", "bundle"] };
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
  const historical = historyPins.find(item => item.op === spec.op) ?? lookupPins.find(item => item.op === spec.op) ??
    rolePins.find(item => item.op === spec.op);
  const history = historical && historyProbe(historical);
  if (history?.lookup) bound.add(history.lookup === "search" ? "q" : "name");
  const alias = historical ?? defaults.find(item => item.op === spec.op);
  const nav = alias ?? navigationPins.find(item => item.op === spec.op);
  const pin = nav ?? pins.find(item => item.op === spec.op);
  const kind = /^files\.(teams|shared|sharepoint)\.(library|entry|default\.(?:version|permission))$/;
  if (!pin && !("library" in spec) && !kind.test(spec.produces?.kind ?? "") &&
      !Object.values(spec.consumes ?? {}).some(rule => kind.test(rule.kind)) &&
      !/^\/(?:sites|groups)\/[^/]+\/(?:drives?$|drive\/(?:items(?:\/|$)|root\/delta$))/i.test(spec.path)) return;
  const { label: _label, description: _description, example: _example, terms: _terms, source: _source, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid library contract");
  }
  const { library, operationId } = pin;
  const root = !!alias || pin.target === "drives";
  const { key, from: [authority] } = parents[library];
  if (root) bound.add(alias ? "driveId" : key);
  const membership = library === "shared" ? groupMembershipProbe(operationId) :
    library === "teams" ? joined(operationId) : undefined;
  const action = history?.lookup ? "browse" : history ? (history.delta ? undefined : "get") :
    nav?.op.split(".").at(-1) as Navigation | undefined;
  return { library, root, implicit: !!alias, key, authority, membership, action, history, select: history?.lookup ? lookupSelect : history ?
    (history.delta ? [...driveDeltaSelect, "sharepointIds"] : []) : nav ?
    [...(alias && action === "children" ? ["id"] : []), "sharepointIds", "deleted", "malware", "file", "root", "package", "pendingOperations", "specialFolder", "bundle"] :
    root ? ["sharepointIds", "deleted", "malware"] : ["sharepointIds"] };
}

function guid(value: unknown) {
  const parsed = identifiers.guid.safeParse(value);
  if (!parsed.success || /^0{8}-0{4}-0{4}-0{4}-0{12}$/.test(parsed.data)) throw new GraphError("provider_error");
  return parsed.data.toLowerCase();
}

function checkParentSite(policy: Policy, args: Record<string, unknown>, parent: Record<string, unknown>,
  tenant: string, site: string, web: string, list: string) {
  const expectedSite = "," + site + "," + web;
  function sameSite(value: unknown) {
    if (typeof value !== "string") return false;
    const name = value.toLowerCase();
    return name === site || identifiers.siteId.safeParse(name).success && name.endsWith(expectedSite) &&
      (policy.library !== "sharepoint" || name === String(args.siteId).toLowerCase());
  }
  if (parent.siteId != null && !sameSite(parent.siteId)) throw new GraphError("provider_error");
  const nested = parent.sharepointIds;
  if (nested != null && (!object(nested) || nested.tenantId != null && guid(nested.tenantId) !== tenant ||
      nested.siteId != null && guid(nested.siteId) !== site || nested.webId != null && guid(nested.webId) !== web ||
      nested.listId != null && guid(nested.listId) !== list)) throw new GraphError("provider_error");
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
    if (!object(parent) || parent.driveId !== drive || parent.shareId != null ||
        parent.driveType !== "documentLibrary" || !identifiers.driveItemId.safeParse(parent.id).success ||
        (!policy.action && parent.path !== "/drives/" + drive + "/root:") || !Number.isSafeInteger(row.size) || Number(row.size) < 0) {
      throw new GraphError("provider_error");
    }
    checkParentSite(policy, args, parent, tenant, site, web, list);
  } else if (row.driveType !== "documentLibrary") throw new GraphError("provider_error");
  return seal(policy.library, args[policy.key], drive, tenant, site, web, list);
}

type Policy = NonNullable<ReturnType<typeof libraryPolicy>>;
type Proof = { args: Record<string, unknown>; libraries: Map<string, string>; directories: Map<string, string>; entries: Map<string, string> };

// Only a listing can confer navigation. The sealed item and directory digests
// are metadata proofs, never home-drive, workbook or download authorities.
export function libraryInput(policy: Policy, proof?: Proof) {
  if (!policy.root) return;
  const location = proof?.libraries.get("driveId");
  if (!location) throw new GraphError("invalid_arguments");
  if (policy.action !== "children" && policy.action !== "get") return { location };
  const entry = proof?.entries.get("driveItemId");
  const directory = proof?.directories.get("driveItemId");
  if (location !== proof?.libraries.get("driveItemId") || !entry || policy.action === "children" && !directory) {
    throw new GraphError("invalid_arguments");
  }
  const selected = policy.history?.roles ? "permissionId" : "versionId";
  if (policy.history && (directory || proof?.args[selected] != null &&
      (proof.entries.get(selected) !== entry || proof.libraries.get(selected) !== location))) {
    throw new GraphError("invalid_arguments");
  }
  return { location, entry, directory };
}

function seal(...parts: unknown[]) {
  return createHash("sha256").update(JSON.stringify(parts)).digest("base64url");
}

export function libraryReceipts(policy: Policy, rows: unknown[], args: Record<string, unknown>, tid: string,
  input?: ReturnType<typeof libraryInput>) {
  const seen = new Set<string>();
  let rootId: unknown;
  return rows.map(row => {
    const library = libraryStamp(policy, row, args, tid);
    if (policy.root && library !== input?.location) throw new GraphError("provider_error");
    if (!policy.action) return { library };
    if (!object(row) || !object(row.parentReference) || !object(row.sharepointIds) ||
        typeof row.id !== "string" || !identifiers.driveItemId.safeParse(row.id).success ||
        row.id.toLowerCase() === "root" || seen.has(row.id) || row.id === row.parentReference.id ||
        ["root", "package", "pendingOperations", "specialFolder", "bundle", "@odata.nextLink", "@odata.deltaLink", "value"]
          .some(key => row[key] != null) || !folderName(row.name)) throw new GraphError("provider_error");
    seen.add(row.id);
    const facet = row.folder;
    const folder = object(facet);
    if (folder ? row.file != null || !Number.isSafeInteger(facet.childCount) || Number(facet.childCount) < 0 :
        row.folder !== undefined || !object(row.file)) throw new GraphError("provider_error");
    const parent = row.parentReference;
    const path = breadcrumb(parent.path, String(args.driveId));
    if (!path || path.length && parent.name != null && parent.name !== path.at(-1)) throw new GraphError("provider_error");
    if (policy.action === "browse") {
      rootId ??= parent.id;
      if (path.length || parent.id !== rootId) throw new GraphError("provider_error");
    }
    if (policy.action === "children" && (!path.length || parent.id !== args.driveItemId ||
        input?.directory !== seal(library, parent.id, path))) throw new GraphError("provider_error");
    const entry = seal(library, row.id, guid(row.sharepointIds.listItemUniqueId), parent.id, path, row.name, folder);
    if (policy.action === "get" && (row.id !== args.driveItemId || entry !== input?.entry)) throw new GraphError("provider_error");
    return { library, entry, directory: folder ? seal(library, row.id, [...path, row.name]) : undefined };
  });
}

// A version has no reliable parent or location fields. A tombstone may also
// omit them. Corroborate the selected entry or default library on both sides
// of every response, including continuations, under this exact read grant.
export function verifyLibraryHistory(policy: Policy, args: Record<string, unknown>, tid: string,
  input?: ReturnType<typeof libraryInput>) {
  const helper = policy.history;
  if (!helper || !input) throw new GraphError("invalid_arguments");
  const path = helper.path.replace(/\{[\w-]+\}/g, slot =>
    encodeURIComponent(String(args[slot === "{driveItem-id}" ? "driveItemId" : policy.key])));
  const probe = new URL("https://graph.microsoft.com/" + helper.version + path);
  probe.searchParams.set("$select", helper.select.join(","));
  return async (get: (url: string) => Promise<Record<string, unknown>>) => {
    const row = await get(probe.href);
    if (row.error != null || row.value != null || row["@odata.nextLink"] != null || row["@odata.deltaLink"] != null) {
      throw new GraphError("provider_error");
    }
    if (helper.delta || helper.lookup) {
      if (row.id !== args.driveId || libraryStamp({ ...policy, root: false }, row, args, tid) !== input.location) {
        throw new GraphError("unavailable");
      }
    } else libraryReceipts(policy, [row], args, tid, input);
  };
}

export function historyReceipts(policy: Policy, rows: unknown[], args: Record<string, unknown>, tid: string,
  input?: ReturnType<typeof libraryInput>) {
  if (!input) throw new GraphError("invalid_arguments");
  const { location: library, entry } = input;
  return rows.map(row => {
    if (!object(row) || row.error != null || row.remoteItem != null) throw new GraphError("provider_error");
    if (policy.history?.roles) {
      if (!entry) throw new GraphError("unavailable");
    } else if (policy.history?.lookup) {
      checkLookup(policy.history.lookup, row, args);
      if (libraryStamp(policy, row, args, tid) !== library) throw new GraphError("unavailable");
    } else if (policy.history?.delta) {
      // Tombstones may lack all parent fields. Any returned realm evidence
      // must corroborate the selected library and its fresh drive probes.
      const parent = object(row.parentReference) ? row.parentReference : undefined;
      const ids = row.sharepointIds;
      // A live child can omit parentReference.path in delta, but it must
      // still corroborate this drive. Root rows and tombstones can be sparse.
      if (row.deleted == null && row.root == null && parent?.driveId !== args.driveId) throw new GraphError("unavailable");
      if (ids != null || parent?.siteId != null || parent?.sharepointIds != null) {
        if (!object(ids)) throw new GraphError("unavailable");
        const site = guid(ids.siteId), web = guid(ids.webId), list = guid(ids.listId), tenant = guid(ids.tenantId);
        if (tenant !== guid(tid) || seal(policy.library, args[policy.key], args.driveId, tenant, site, web, list) !== library) {
          throw new GraphError("unavailable");
        }
        if (parent) checkParentSite(policy, args, parent, tenant, site, web, list);
      }
    } else if (!entry || !Number.isSafeInteger(row.size) || Number(row.size) < 0 ||
        row["@odata.type"] != null && row["@odata.type"] !== "#microsoft.graph.driveItemVersion") {
      throw new GraphError("provider_error");
    }
    return { library, entry };
  });
}
