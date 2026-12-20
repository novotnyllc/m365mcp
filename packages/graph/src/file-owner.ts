import { metricRow } from "./file-metrics.ts";
import { checkLookup, lookups, lookupSelect, roleSelectors } from "./file-selectors.ts";
import { driveDeltaSelect } from "./file-delta.ts";
import type { ReadSpec } from "./contracts.ts";
import { fileChecks, fileEvidence, fileRealm, rootDigest, matchesDirectory, rootChecks, rootEvidence } from "./file-evidence.ts";
import { sharingSelect, sharingStamp } from "./file-sharing.ts";
import { GraphError, object } from "./mail.ts";
import type { resolveReferences } from "./references.ts";

type Wire = Omit<Extract<ReadSpec, { method: "GET" }>, "label" | "description" | "terms" | "example">;
type Target = "me" | "users" | "drives";
const base = { revision: "1", source: "Files", topic: "files.owner", scope: "Files.Read",
  version: "beta", method: "GET", effect: "read", paging: "single" } as const;
const drive = { kind: "files.drive", from: ["files.drives.list"] };
const item = { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"],
  parents: ["driveId"] };
const drivePath = "/drives/{drive-id}";
const byId = "/items/{driveItem-id}";
const version = "/versions/{driveItemVersion-id}";
const properties = { id: "driveItemId", name: "string", size: "number" } as const;
const versionFields = { id: "versionId", size: "number", lastModifiedDateTime: "string" } as const;
const descriptor = (slug: string, path: string, api = "beta") =>
  api + ":api/" + slug + ".md#GET " + path.replace(/\{[\w-]+\}/g, "{}");

function selected(target: Target): Wire[] {
  const prefix = "files.owner." + target + ".";
  const path = (target === "drives" ? drivePath : target === "me" ? "/me/drive" : "/users/{user-id}/drive") + byId;
  const ids: Record<string, string> = { "driveItem-id": "driveItemId" };
  if (target === "drives") ids["drive-id"] = "driveId";
  const common = { ...base, target, ids, args: { driveId: "driveId", driveItemId: "driveItemId" },
    consumes: { driveId: drive, driveItemId: item } } as const;
  const history: Wire = {
    ...common, op: prefix + "version", path: path + version, documentation: "driveitemversion-get",
    operationId: target === "drives" ? "drives.items.GetVersions" : descriptor("driveitemversion-get", path + version),
    args: { ...common.args, versionId: "versionId" }, ids: { ...ids, "driveItemVersion-id": "versionId" },
    consumes: { ...common.consumes, versionId: { kind: target === "drives" ? "files.version" : prefix + "version",
      from: [target === "drives" ? "files.drive.item.versions.list" : prefix + "versions"], parents: ["driveId", "driveItemId"] } },
    skipSelect: true, fields: versionFields,
  };
  if (target === "drives") return [history];
  const media = (binary: "textRange" | "textDownload"): Wire => {
    const stream = binary === "textRange";
    const route = path + (stream ? "/contentStream" : "/content");
    const documentation = stream ? "driveitem-get-contentstream" : "driveitem-get-content";
    return { ...common, op: prefix + binary, path: route, documentation, operationId: descriptor(documentation, route),
      binary, args: { ...common.args, offset: "integer", length: "integer" },
      fields: { base64: "string", mediaType: "string", offset: "number", total: "number" } };
  };
  return [
    { ...common, op: prefix + "item", path, documentation: "driveitem-get", operationId: descriptor("driveitem-get", path),
      fields: properties },
    { ...common, op: prefix + "children", path: path + "/children", paging: "page", documentation: "driveitem-list-children",
      operationId: descriptor("driveitem-list-children", path + "/children"), pagingKey: "$skipToken",
      fields: { name: "string", size: "number" } },
    { ...common, op: prefix + "versions", path: path + "/versions", paging: "page", documentation: "driveitem-list-versions",
      operationId: descriptor("driveitem-list-versions", path + "/versions"), skipTop: true, skipSelect: true,
      produces: { field: "id", kind: prefix + "version" }, fields: versionFields },
    history, media("textRange"), media("textDownload"),
  ];
}

const boundDrive = { ...base, target: "drives", args: { driveId: "driveId" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: drive } } as const;
function changes(target: Target): Wire {
  const path = (target === "drives" ? drivePath : target === "me" ? "/me/drive" : "/users/{user-id}/drive") + "/root/delta";
  return { ...base, op: "files.owner." + target + ".delta", target, path, documentation: "driveitem-delta",
    operationId: descriptor("driveitem-delta", path), paging: "page",
    ...(target === "drives" ? { args: boundDrive.args, ids: boundDrive.ids, consumes: boundDrive.consumes } : {
      args: { driveId: "driveId", rootId: "driveItemId" },
      consumes: { driveId: drive, rootId: { kind: "files.driveRoot", from: ["files.drive.root.get"], parents: ["driveId"] } },
    }),
    fields: { marker: "string", removed: "boolean", name: { nullable: "string" } } };
}

const pins: Wire[] = [
  { ...base, target: "users", op: "files.owner.users.list", path: "/users/{user-id}/drives", operationId: "users.ListDrives",
    documentation: "drive-list", paging: "page", fields: { name: "string", driveType: "string" }, pagingKey: "$skipToken" },
  { ...boundDrive, op: "files.owner.drives.metadata", path: drivePath, operationId: "drives.drive.GetDrive",
    documentation: "drive-get", fields: { id: "driveId", name: "string", driveType: "string" } },
  { ...boundDrive, op: "files.owner.drives.root", path: drivePath + "/root", operationId: "drives.GetRoot",
    documentation: "driveitem-get", fields: { name: "string", size: "number" } },
  ...selected("drives"), ...selected("me"), ...selected("users"),
  changes("drives"), changes("me"), changes("users"),
];
const boundItem = { ...boundDrive, args: { ...boundDrive.args, driveItemId: "driveItemId" },
  ids: { ...boundDrive.ids, "driveItem-id": "driveItemId" }, consumes: { driveId: drive, driveItemId: item } } as const;
const analytics = { ...boundItem, documentation: "itemanalytics-get", skipSelect: true } as const;
const counts = { access: { actionCount: "number", actorCount: "number" } } as const;
const metrics: Wire[] = [
  { ...analytics, op: "files.owner.drives.accessCounts", operationId: "drives.items.GetAnalytics",
    path: drivePath + byId + "/analytics", fields: { allTime: counts, lastSevenDays: counts } },
  ...(["allTime", "lastSevenDays"] as const).map(window => ({
    ...analytics, op: "files.owner.drives." + window, version: "v1.0" as const, fields: counts,
    path: drivePath + byId + "/analytics/" + window,
    operationId: window === "allTime" ? "drives.items.analytics.GetAllTime" : "drives.items.analytics.GetLastSevenDays",
  })),
  ...(["drive", "file"] as const).flatMap((level): Wire[] => {
    const selected = level === "file";
    const path = drivePath + (selected ? byId : "") + "/activities";
    const common = { ...(selected ? boundItem : boundDrive), path, documentation: "itemactivity-list",
      paging: "page", skipTop: true, skipSelect: true } as const;
    const prefix = "files.owner.drives." + level;
    return [
      { ...common, op: prefix + "Recorded", operationId: selected ? "drives.items.ListActivities" : "drives.ListActivities",
        fields: { times: { recordedDateTime: "string" } } },
      { ...common, op: prefix + "Activity", operationId: descriptor("itemactivity-list", path, "v1.0"),
        version: "v1.0", fields: { activityDateTime: "string" } },
    ];
  }),
];
export function metricSpecs() { return structuredClone(metrics); }
const lookupPins: Wire[] = [...lookups(changes("me")), ...lookups(changes("users"))];
function defaultRoles(target: "me" | "users") {
  const parent = selected(target).find(s => s.op.endsWith(".item"))!;
  return roleSelectors({ ...parent, consumes: { driveId: drive, driveItemId: {
    kind: "files.sharing.item", from: ["files.sharing.status"], parents: ["driveId"] } } });
}
// The existing drive-specific list returns roles only. An explicit-drive
// point lookup can use a permission selected in the signed-in default drive
// only when the item, business drive and sharing receipt still match.
const meRoles = defaultRoles("me");
const rolePins: Wire[] = [...meRoles, ...defaultRoles("users"), {
  ...meRoles[1], op: "files.owner.drives.permission", target: "drives",
  ids: { ...meRoles[1].ids, "drive-id": "driveId" }, operationId: "drives.items.GetPermissions",
  path: drivePath + byId + "/permissions/{permission-id}",
}];
export function ownerRoleSpecs() { return structuredClone(rolePins); }
export function ownerLookupSpecs() { return structuredClone(lookupPins); }
export function ownerSpecs() { return structuredClone(pins); }

function mode(spec: Wire) { return spec.op.slice(spec.op.lastIndexOf(".") + 1); }

// The /users selector is never an argument. Both implicit drive routes need
// the very same owner and listing proofs as explicit /drives requests.
export function ownerPolicy(spec: ReadSpec, bound: Set<string>) {
  const metric = metrics.find(p => p.op === spec.op);
  const pin = metric ?? pins.find(p => p.op === spec.op) ?? lookupPins.find(p => p.op === spec.op) ?? rolePins.find(p => p.op === spec.op);
  if (!pin && !spec.op.startsWith("files.owner.") && !spec.produces?.kind.startsWith("files.owner.") &&
      !Object.values(spec.consumes ?? {}).some(c => c.kind.startsWith("files.owner.")) &&
      !/^\/drives\/[^/]+\/(?:activities|items\/[^/]+\/(?:activities|analytics))(?:\/|$)/i.test(spec.path) &&
      !/^\/users\/[^/]+\/drives?(?:\/|$)/i.test(spec.path) &&
      !/^\/me\/drive\/items\/[^/]+(?:$|\/(?:versions|children|content|contentStream|permissions)(?:\/|$))/i.test(spec.path)) return;
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid owned drive request");
  }
  const action = mode(pin);
  const implicit = pin.target !== "drives" && action !== "list";
  if (implicit) bound.add("driveId");
  const lookup = action === "search" || action === "byName" ? action : undefined;
  if (action === "delta" || lookup) {
    if (lookup) bound.add(lookup === "search" ? "q" : "name");
    if (implicit) bound.add("rootId");
    return { action, implicit, self: pin.target === "users", select: lookup ? lookupSelect : driveDeltaSelect, marker: lookup ? undefined : "series-v1",
      helper: implicit ? { method: "GET", version: "v1.0", path: "/me/drive/root",
        operationId: descriptor("driveitem-get", "/me/drive/root", "v1.0"), documentation: "driveitem-get",
        scope: pin.scope, authority: pin.op, consumer: pin.operationId, select: rootChecks } : undefined };
  }
  if (pin.binary) { bound.add("offset"); bound.add("length"); }
  const roles = action === "roles" || action === "permission";
  const probe = ["children", "versions", "version"].includes(action) || pin.binary || roles || !!metric?.args?.driveItemId;
  const path = pin.path.split(byId)[0] + byId;
  const select = action === "list" || action === "metadata" ? ["id", "name", "driveType", "owner"] :
    action === "root" ? rootChecks : action === "item" ? fileChecks :
    action === "children" ? ["name", "size", "parentReference", "remoteItem", "deleted"] : undefined;
  return { action, implicit, self: pin.target === "users", select, metric: metric ? (probe ? "file" : "drive") : undefined,
    helper: probe ? { method: "GET", version: "v1.0", path, operationId: implicit ?
      descriptor("driveitem-get", path, "v1.0") : "drives.GetItems", documentation: "driveitem-get",
      scope: pin.scope, authority: pin.op, consumer: pin.operationId, select: roles ? sharingSelect : fileChecks } : undefined };
}

function requireFile(value: unknown): asserts value {
  if (!value) throw new GraphError("unavailable");
}

type Policy = NonNullable<ReturnType<typeof ownerPolicy>>;
type Proof = Awaited<ReturnType<typeof resolveReferences>>;
export async function ownerRequest(policy: Policy, url: string, proof: Proof | undefined, tid: string, oid: string,
  get: (url: string) => Promise<Record<string, unknown>>) {
  const { action, helper } = policy;
  if (action === "list") return get(url);
  const driveId = proof?.args.driveId, id = proof?.args.driveItemId;
  requireFile(proof && proof.business.has("driveId") && typeof driveId === "string");
  if (action === "metadata" || action === "root" || policy.metric === "drive") return get(url);
  if (action === "delta" || action === "search" || action === "byName") {
    if (!helper) return get(url);
    const root = proof.roots.get("rootId");
    requireFile(root);
    const checkRoot = async () => {
      const request = new URL("https://graph.microsoft.com/v1.0/me/drive/root");
      request.searchParams.set("$select", helper.select.join(","));
      const row = await get(request.href);
      requireFile(row.id === proof.args.rootId && !Object.hasOwn(row, "value") && !Object.hasOwn(row, "@odata.deltaLink") &&
        rootEvidence(row, tid, driveId) === root);
    };
    await checkRoot();
    const data = await get(url);
    await checkRoot();
    if (action !== "delta") {
      const rows = action === "search" ? data.value : [data];
      requireFile(Array.isArray(rows) && rows.length <= 10 && typeof proof.args.rootId === "string");
      for (const row of rows) {
        const { parent, path } = checkLookup(action, row, proof.args);
        requireFile(object(row) && typeof parent.id === "string" &&
          (parent.driveType == null || parent.driveType === "business") &&
          (path.length === 0) === (parent.id === proof.args.rootId));
        const realm = fileRealm(row, tid, { driveId, parentId: parent.id });
        requireFile(realm && rootDigest(realm, driveId, proof.args.rootId) === root);
      }
    }
    return data;
  }
  const folder = proof.directories.get("driveItemId"), file = proof.files.get("driveItemId");
  const roles = action === "roles" || action === "permission";
  const shared = proof.sharing.get("driveItemId");
  requireFile(typeof id === "string" && (roles ? shared && (action === "roles" || shared === proof.sharing.get("permissionId")) :
    action === "children" ? folder : file));
  const verify = (row: Record<string, unknown>) => {
    requireFile(row.id === id && !Object.hasOwn(row, "value") && !Object.hasOwn(row, "error") &&
      object(row.parentReference) && row.parentReference.driveId === driveId);
    if (roles) requireFile(sharingStamp(row, tid, oid, driveId) === shared);
    else if (action === "children") requireFile(matchesDirectory(row, tid, driveId, folder));
    else requireFile(file && fileEvidence(row, tid, file.parentId ? { driveId, parentId: file.parentId } : undefined)?.digest === file.digest);
  };
  if (!helper) {
    const data = await get(url);
    verify(data);
    return data;
  }
  const probe = new URL("https://graph.microsoft.com/v1.0" + helper.path.replace("{user-id}", oid)
    .replace("{drive-id}", encodeURIComponent(driveId)).replace("{driveItem-id}", encodeURIComponent(id)));
  probe.searchParams.set("$select", helper.select.join(","));
  verify(await get(probe.href));
  const data = await get(url);
  verify(await get(probe.href));
  return data;
}

export function ownerRow(policy: Policy, row: unknown, args: Record<string, unknown>, identity?: { tid?: string; oid?: string }) {
  requireFile(object(row) && identity?.tid && identity.oid && !Object.hasOwn(row, "@removed"));
  if (policy.metric) return metricRow(policy.action, row);
  switch (policy.action) {
    case "list": case "metadata":
      requireFile(object(row.owner) && object(row.owner.user) && typeof row.owner.user.id === "string" &&
        row.owner.user.id.toLowerCase() === identity.oid.toLowerCase() && row.driveType === "business");
      break;
    case "root":
      requireFile(typeof args.driveId === "string" && rootEvidence(row, identity.tid, args.driveId));
      break;
    case "children":
      requireFile(object(row.parentReference) && row.parentReference.driveId === args.driveId &&
        row.parentReference.id === args.driveItemId && row.parentReference.shareId == null &&
        (row.parentReference.driveType == null || row.parentReference.driveType === "business") &&
        row.remoteItem == null && row.deleted == null);
      break;
    case "versions": case "version":
      requireFile(typeof row.size === "number" && Number.isSafeInteger(row.size) && row.size >= 0);
  }
  return row;
}
