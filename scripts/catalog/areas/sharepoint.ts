import { assertVocabularies, groupSiteSelections, withVocabularies } from "./sharepoint-vocabulary.proofs.ts";
import assert from "node:assert/strict";
import { changes } from "../../../packages/graph/src/changes/sharepoint.ts";
import { assertPlacements, assertSiteNavigation, siteNavigationSelections, withSiteNavigation } from "./sharepoint-navigation.proofs.ts";
import { assertGeneralTermRoutes, generalTermSelections } from "./sharepoint-general.proofs.ts";
import { assertTermRoutes, termSelections } from "./sharepoint-terms.proofs.ts";
import { heldBranchReads, pendingSiteReads, reads } from "../../../packages/graph/src/reads/sharepoint.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Evidence, Family, Rule, Source } from "../families.ts";

type Names = Readonly<{ one: string; many: string; as?: string }>;
type Action = Readonly<{
  on: readonly string[]; collection: boolean; methods: readonly string[]; task: string; effect: string; spelling: boolean;
}>;
type State =
  | { kind: "root" }
  | { kind: "hostpath" }
  | { kind: "collection"; seg: string; names: Names; parent: string }
  | { kind: "entity"; seg: string; names: Names }
  | { kind: "single"; seg: string; name: string }
  | { kind: "leaf"; key: string; action: Action; label: string; seg: string; parent: string };
type Table<T> = Readonly<Record<string, T>>;

const ID = /^\{[^{}/]*\}$/;
const GUID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;
const HOST = /^[a-z0-9-]+(?:\.[a-z0-9-]+)+$/;
const HOST_PATH = /^\{[^{}/]*\}:$/;

function n(one: string, many = one + "s", as?: string): Names {
  return as === undefined ? { one, many } : { one, many, as };
}
function act(on: string, collection: boolean, methods: string, task: string, effect: string, spelling = false): Action {
  return { on: on.split(" "), collection, methods: methods.split(" "), task, effect, spelling };
}
function get<T>(table: Table<T>, key: string): T | undefined {
  return Object.hasOwn(table, key) ? table[key] : undefined;
}
function lookup<T>(table: Table<Table<T>>, key: string, parent: string): T | undefined {
  const row = get(table, key);
  return row && (get(row, parent) ?? get(row, "*"));
}

const why = {
  template: "reference request has no OpenAPI template in this version",
  generated: "generated write has no matching reference page",
  spelling: "reference request spells a segment differently from the OpenAPI operation and no equivalence is assumed",
  literal: "reference request uses literal example identifiers or host names",
  slash: "reference request has a trailing slash",
  malformed: "reference request template is malformed",
  people: "user profile data reached through SharePoint metadata is not a SharePoint task and needs People review",
  protection: "information protection reached through a site has no SharePoint reference page and needs separate review",
  fullControl: "site permission management; the pinned site permission list page requires Sites.FullControl.All",
  createSite: "creates a tenant site with Sites.Create.All and needs scope review",
  variant: "group-scoped variant of an app-only route is undocumented and is not treated as app-only",
  adminVariant: "undocumented variant of an admin-only action is not treated as admin-only",
  migrationReview: "cross-organization migration route without a matching reference page",
  appOnly: "app-only: pinned permissions mark delegated access as not supported",
  admin: "admin-only: pinned page requires the SharePoint Administrator role and Sites.Archive.All",
  migration: "tenant administration outside scope: cross-organization SharePoint migration requires SharePointCrossTenantMigration permissions",
};

// Owner selectors stay separate targets: no selector is treated as an alias of another.
const owners: readonly (readonly [RegExp, string])[] = [
  [/^\/groups\/\{[^{}/]*\}(?=\/sites(?:\/|$))/, "group by ID"],
  [/^\/me(?=\/followedSites(?:\/|$))/, "own profile"],
  [/^\/users\/\{[^{}/]*\}(?=\/followedSites(?:\/|$))/, "user by ID"],
  [/^(?=\/(?:sites|termStore|solutions)(?:\/|$))/, "tenant"],
];

// Child collections by segment, named per parent segment ("" is the owner root, "*" any parent).
const collections: Table<Table<Names>> = {
  sites: { "": n("site"), sites: n("subsite") },
  followedSites: { "": n("followed site") },
  lists: { sites: n("list") },
  items: { lists: n("list item"), sites: n("item of site", "items of site"), recycleBin: n("recycle bin item", undefined, "recycleBinItems") },
  columns: {
    sites: n("site column"), lists: n("list column"), contentTypes: n("content type column"),
    horizontalSections: n("section column", undefined, "sectionColumns"),
  },
  contentTypes: { sites: n("site content type"), lists: n("list content type") },
  baseTypes: { contentTypes: n("base content type") },
  columnLinks: { contentTypes: n("column link") },
  columnPositions: { contentTypes: n("column position") },
  versions: { items: n("item version") },
  documentSetVersions: { items: n("document set version") },
  activities: {
    items: n("item activity", "item activities"), lists: n("list activity", "list activities"),
    itemActivityStats: n("activity in activity stat", "activities in activity stat"),
  },
  itemActivityStats: { analytics: n("item activity stat") },
  permissions: { sites: n("site permission"), lists: n("list permission"), items: n("item permission"), driveItem: n("drive item permission") },
  subscriptions: { lists: n("list subscription") },
  operations: { sites: n("site operation"), lists: n("list operation") },
  contentModels: { sites: n("content model") },
  documentProcessingJobs: { sites: n("document processing job") },
  extensions: { sites: n("site extension") },
  externalColumns: { sites: n("external column") },
  pages: { sites: n("page") },
  pageTemplates: { sites: n("page template") },
  horizontalSections: { canvasLayout: n("horizontal section") },
  webParts: { sitePage: n("web part"), pageTemplates: n("web part") },
  webparts: { sectionColumns: n("web part"), verticalSection: n("web part"), sitePage: n("web part") },
  serviceProvisioningErrors: {
    createdByUser: n("creator service provisioning error"), lastModifiedByUser: n("last modifier service provisioning error"),
  },
  termStores: { sites: n("term store") },
  groups: { termStore: n("term group"), termStores: n("term group") },
  sets: { termStore: n("term set"), termStores: n("term set"), groups: n("term set"), parentGroup: n("term set") },
  terms: { sets: n("term") },
  children: { sets: n("child term"), terms: n("child term"), children: n("child term") },
  relations: { sets: n("term relation"), terms: n("term relation"), children: n("term relation") },
  recoveryKeys: { bitlocker: n("BitLocker recovery key") },
  dataLossPreventionPolicies: { informationProtection: n("data loss prevention policy", "data loss prevention policies") },
  labels: { policy: n("information protection label") },
  sensitivityLabels: { informationProtection: n("sensitivity label") },
  sublabels: { sensitivityLabels: n("sublabel") },
  threatAssessmentRequests: { informationProtection: n("threat assessment request") },
  results: { threatAssessmentRequests: n("threat assessment result") },
  crossOrganizationMigrationTasks: { migrations: n("cross-organization migration task") },
  crossOrganizationGroupMappings: { migrations: n("cross-organization group mapping") },
  crossOrganizationUserMappings: { migrations: n("cross-organization user mapping") },
};

const singles: Table<Table<string>> = {
  analytics: { sites: "site analytics", items: "item analytics" },
  allTime: { analytics: "all-time analytics" },
  lastSevenDays: { analytics: "last-seven-days analytics" },
  driveItem: { items: "drive item", activities: "drive item of activity" },
  listItem: { activities: "list item of activity" },
  content: { driveItem: "file content" },
  contentStream: { driveItem: "file content stream" },
  fields: { items: "item fields", versions: "version fields", documentSetVersions: "document set version fields" },
  createdByUser: { "*": "creator" },
  lastModifiedByUser: { "*": "last modifier" },
  mailboxSettings: { createdByUser: "creator mailbox settings", lastModifiedByUser: "last modifier mailbox settings" },
  canvasLayout: { sitePage: "canvas layout", pageTemplates: "canvas layout" },
  verticalSection: { canvasLayout: "vertical section" },
  base: { contentTypes: "base content type" },
  sourceColumn: { columns: "source column" },
  recycleBin: { sites: "recycle bin" },
  termStore: { "": "default term store", sites: "site term store" },
  parentGroup: { sets: "parent term group" },
  set: { terms: "term set of term", children: "term set of child term", relations: "term set of relation" },
  fromTerm: { relations: "from term" },
  toTerm: { relations: "to term" },
  informationProtection: { sites: "information protection" },
  bitlocker: { informationProtection: "BitLocker" },
  policy: { informationProtection: "information protection policy" },
  sensitivityPolicySettings: { informationProtection: "sensitivity policy settings" },
  rights: { sensitivityLabels: "label usage rights", sublabels: "sublabel usage rights" },
  settings: { sites: "site settings" },
  solutions: { "": "solutions" },
  sharePoint: { solutions: "SharePoint solution" },
  migrations: { sharePoint: "SharePoint migrations" },
};

// Type casts keep their own names: [collection segment, names, documented spelling differs]
const casts: Table<readonly [string, Names, boolean]> = {
  "graph.sitePage": ["pages", n("site page (graph.sitePage cast)", "site pages (graph.sitePage cast)", "sitePage"), false],
  "microsoft.graph.sitePage": ["pages", n("site page", undefined, "sitePage"), false],
  "microsoft.graph.sitepage": ["pages", n("site page", undefined, "sitePage"), true],
  "microsoft.graph.newsLinkPage": ["pages", n("news link page", undefined, "newsLinkPage"), false],
  "microsoft.graph.pageTemplate": ["pageTemplates", n("page template (pageTemplate cast)", "page templates (pageTemplate cast)", "pageTemplateCast"), false],
};

// Keyed segments that select one entity: [parent segment, names]
const keyed: Table<readonly [string, Names]> = {
  "crossOrganizationGroupMappings(sourceGroupObjectId)": ["migrations", n("cross-organization group mapping by source group")],
  "crossOrganizationUserMappings(sourceUserPrincipalName)": ["migrations", n("cross-organization user mapping by source user")],
};

// Actions and functions; % is the collection, entity or single they act on.
const actions: Table<readonly Action[]> = {
  "delta()": [act("sites items", true, "GET", "track changes to %", "read")],
  "delta(token)": [act("items", true, "GET", "track changes to % from token", "read")],
  delta: [act("sites items", true, "GET", "track changes to %", "read", true)],
  "getAllSites()": [act("sites", true, "GET", "list all sites", "read")],
  getAllSites: [act("sites", true, "GET", "list all sites", "read", true)],
  "getOperationStatus(operationId)": [act("sites", true, "GET", "get site operation status", "read")],
  add: [act("sites", true, "POST", "add sites", "add"), act("followedSites", true, "POST", "follow sites", "follow")],
  remove: [act("sites", true, "POST", "remove sites", "remove"), act("followedSites", true, "POST", "unfollow sites", "unfollow")],
  addCopy: [act("contentTypes", true, "POST", "add copy of content type", "copy")],
  addCopyFromContentTypeHub: [act("contentTypes", true, "POST", "add content type copy from hub", "copy")],
  "getCompatibleHubContentTypes()": [act("contentTypes", true, "GET", "list compatible hub content types", "read")],
  getCompatibleHubContentTypes: [act("contentTypes", true, "GET", "list compatible hub content types", "read", true)],
  delete: [act("recycleBinItems", true, "POST", "permanently delete recycle bin items", "permanently delete")],
  restore: [
    act("recycleBinItems", true, "POST", "restore recycle bin items", "restore"),
    act("documentSetVersions", false, "POST", "restore document set version", "restore"),
  ],
  createFromTemplate: [act("pages", true, "POST", "create page from template", "create")],
  "getVapidPublicKey()": [act("subscriptions", true, "GET", "get push subscription public key", "read")],
  evaluate: [act("dataLossPreventionPolicies sensitivityLabels sublabels", true, "POST", "evaluate %", "evaluate")],
  evaluateApplication: [act("labels", true, "POST", "evaluate label application", "evaluate")],
  evaluateClassificationResults: [act("labels", true, "POST", "evaluate label classification results", "evaluate")],
  evaluateRemoval: [act("labels", true, "POST", "evaluate label removal", "evaluate")],
  extractLabel: [act("labels", true, "POST", "extract label", "evaluate")],
  "computeInheritance(labelIds,locale,contentFormats)": [act("sensitivityLabels sublabels", true, "GET", "compute inheritance of %", "read")],
  computeRightsAndInheritance: [act("sensitivityLabels sublabels", true, "POST", "compute rights and inheritance of %", "evaluate")],
  "getBySourceGroupMailNickname(sourceGroupMailNickname)": [act("crossOrganizationMigrationTasks", true, "GET", "get migration task by source group", "read")],
  "getBySourceSiteUrl(sourceSiteUrl)": [act("crossOrganizationMigrationTasks", true, "GET", "get migration task by source site", "read")],
  "getBySourceUserPrincipalName(sourcePrincipalName)": [act("crossOrganizationMigrationTasks", true, "GET", "get migration task by source user", "read")],
  publish: [act("contentTypes", false, "POST", "publish content type", "publish"), act("sitePage newsLinkPage", false, "POST", "publish %", "publish")],
  unpublish: [act("contentTypes", false, "POST", "unpublish content type", "unpublish")],
  associateWithHubSites: [act("contentTypes", false, "POST", "associate content type with hub sites", "update")],
  copyToDefaultContentLocation: [act("contentTypes", false, "POST", "copy file to default content location", "copy")],
  "isPublished()": [act("contentTypes", false, "GET", "check whether content type is published", "read")],
  isPublished: [act("contentTypes", false, "GET", "check whether content type is published", "read", true)],
  createLink: [act("items", false, "POST", "create sharing link for list item", "share")],
  grant: [act("permissions", false, "POST", "grant permission to recipients", "share")],
  revokeGrants: [act("permissions", false, "POST", "revoke permission grants", "revoke access")],
  restoreVersion: [act("versions", false, "POST", "restore item version", "restore")],
  addToDrive: [act("contentModels", false, "POST", "apply content model to drive", "update")],
  removeFromDrive: [act("contentModels", false, "POST", "remove content model from drive", "update")],
  "getAppliedDrives()": [act("contentModels", false, "GET", "list drives with content model", "read")],
  getAppliedDrives: [act("contentModels", false, "GET", "list drives with content model", "read", true)],
  saveAsTemplate: [act("sitePage", false, "POST", "save site page as template", "create")],
  getWebPartsByPosition: [act("sitePage", false, "GET POST", "get web parts by position", "read")],
  getPositionOfWebPart: [act("webParts webparts", false, "GET POST", "get web part position", "read")],
  reauthorize: [act("subscriptions", false, "POST", "reauthorize list subscription", "reauthorize")],
  archive: [act("sites", false, "POST", "archive site", "archive")],
  unarchive: [act("sites", false, "POST", "unarchive site", "unarchive")],
  "getActivitiesByInterval()": [act("sites items", false, "GET", "get activities by interval", "read")],
  "getActivitiesByInterval(startDateTime,endDateTime,interval)": [act("sites items", false, "GET", "get activities by interval and range", "read")],
  "getApplicableContentTypesForList(listId)": [act("sites", false, "GET", "list content types applicable to list", "read")],
  getApplicableContentTypesForList: [act("sites", false, "GET", "list content types applicable to list", "read", true)],
  cancel: [act("crossOrganizationMigrationTasks", false, "POST", "cancel migration task", "cancel")],
  decryptBuffer: [act("informationProtection", false, "POST", "decrypt buffer", "cryptographic operation")],
  encryptBuffer: [act("informationProtection", false, "POST", "encrypt buffer", "cryptographic operation")],
  signDigest: [act("informationProtection", false, "POST", "sign digest", "cryptographic operation")],
  verifySignature: [act("informationProtection", false, "POST", "verify signature", "cryptographic operation")],
};
const count = act("*", true, "GET", "count %", "read");
const bulk = new Set(["crossOrganizationGroupMappings", "crossOrganizationUserMappings"]);

function key(segment: string) {
  return segment.replace(/=('?)\{[^{}]*\}\1(?=[,)])/g, "");
}

function leaf(state: Exclude<State, { kind: "root" | "hostpath" | "leaf" }>, k: string, reasons: Set<string>): State | undefined {
  const collection = state.kind === "collection";
  const label = state.kind === "single" ? state.name : state.kind === "collection" ? state.names.many : state.names.one;
  const parent = state.kind === "collection" ? state.parent : state.seg;
  if (collection && k === "$count") return { kind: "leaf", key: k, action: count, label, seg: state.seg, parent };
  for (const action of get(actions, k) ?? []) {
    if (action.collection !== collection || !action.on.includes(state.seg)) continue;
    if (action.spelling) reasons.add(why.spelling);
    return { kind: "leaf", key: k, action, label, seg: state.seg, parent };
  }
}

function step(state: State, segment: string, doc: boolean, chain: string[], reasons: Set<string>): State | undefined {
  const k = key(segment);
  if (state.kind === "leaf") return;
  if (state.kind === "hostpath") {
    if (!ID.test(segment)) return;
    chain.push("site by host name and path");
    return { kind: "entity", seg: "sites", names: n("site by host name and path") };
  }
  if (state.kind === "collection") {
    if (ID.test(segment) || (doc && GUID.test(segment))) {
      if (!ID.test(segment)) reasons.add(why.literal);
      chain.push(state.names.one);
      return { kind: "entity", seg: state.seg, names: state.names };
    }
    if (state.seg === "sites" && state.parent === "") {
      if (k === "root") return (chain.push("root site"), { kind: "entity", seg: "sites", names: n("root site") });
      if (doc && HOST.test(segment)) {
        reasons.add(why.literal);
        chain.push("site by host name");
        return { kind: "entity", seg: "sites", names: n("site by host name") };
      }
      if (doc && HOST_PATH.test(segment)) return { kind: "hostpath" };
    }
    if (state.seg === "contentModels" && (k === "getByName(modelName)" || (doc && k === "getByName"))) {
      if (k === "getByName") reasons.add(why.spelling);
      chain.push("content model by name");
      return { kind: "entity", seg: "contentModels", names: n("content model by name") };
    }
    const cast = get(casts, k);
    if (cast && cast[0] === state.seg) {
      if (cast[2]) reasons.add(why.spelling);
      return { kind: "collection", seg: cast[1].as ?? k, names: cast[1], parent: state.parent };
    }
    return leaf(state, k, reasons);
  }
  const parent = state.kind === "root" ? "" : state.seg;
  const names = lookup(collections, k, parent);
  if (names) {
    if (k === "webparts" && parent === "sitePage") reasons.add(why.spelling);
    if (k === "permissions" && parent === "sites") reasons.add(why.fullControl);
    return { kind: "collection", seg: names.as ?? k, names, parent };
  }
  const single = lookup(singles, k, parent);
  if (single) return (chain.push(single), { kind: "single", seg: k, name: single });
  const selected = get(keyed, k);
  if (selected && selected[0] === parent) {
    chain.push(selected[1].one);
    return { kind: "entity", seg: k, names: selected[1] };
  }
  if (state.kind === "root") return;
  if (state.kind === "entity") {
    if (state.seg === "sites" && k === "getByPath(path)") return (chain.push("site by path"), { kind: "entity", seg: "sites", names: n("site by path") });
    const cast = get(casts, k);
    if (cast && cast[0] === state.seg) {
      if (cast[2]) reasons.add(why.spelling);
      chain[chain.length - 1] = cast[1].one;
      return { kind: "entity", seg: cast[1].as ?? k, names: cast[1] };
    }
  }
  return leaf(state, k, reasons);
}

function walk(row: Source, path: string) {
  const doc = row.kind === "documentation";
  const reasons = new Set<string>();
  const found = owners.map(([pattern, owner]) => [pattern.exec(path)?.[0], owner] as const).find(([match]) => match !== undefined);
  if (!found) return;
  let rest = path.slice(found[0]?.length ?? 0);
  if (doc && rest.endsWith("/")) {
    rest = rest.slice(0, -1);
    reasons.add(why.slash);
  }
  const chain: string[] = [];
  const segs: string[] = [];
  let state: State = { kind: "root" };
  for (const segment of rest.split("/").slice(1)) {
    const next = step(state, segment, doc, chain, reasons);
    if (!next) return;
    segs.push(key(segment));
    state = next;
  }
  if (state.kind === "root" || state.kind === "hostpath") return;
  return { owner: found[1], chain, segs, reasons, state };
}

function decide(method: string, state: State): readonly [string, string] | undefined {
  switch (state.kind) {
    case "collection": {
      const { one, many } = state.names;
      if (method === "GET") return ["list " + many, "read"];
      if (method === "POST") return ["create " + one, state.seg === "permissions" ? "share" : state.seg === "subscriptions" ? "subscribe" : "create"];
      if (method === "PATCH" && bulk.has(state.seg)) return ["update " + many + " in bulk", "update"];
      return;
    }
    case "entity": {
      const { one } = state.names;
      const access = state.seg === "permissions";
      if (method === "GET") return ["get " + one, "read"];
      if (method === "PATCH") return ["update " + one, access ? "change access" : "update"];
      if (method === "DELETE") return ["delete " + one, access ? "remove access" : "delete"];
      return;
    }
    case "single":
      if (method === "GET") return ["get " + state.name, "read"];
      if (method === "PATCH") return ["update " + state.name, "update"];
      if (method === "DELETE") return ["delete " + state.name, "delete"];
      if (method === "PUT") return ["replace " + state.name, "replace"];
      return;
    case "leaf":
      return state.action.methods.includes(method) ? [state.action.task.replace("%", state.label), state.action.effect] : undefined;
    default:
      return;
  }
}

function evidence(row: Source, slug: string) {
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  return pages.includes(slug) ? slug
    : "https://learn.microsoft.com/en-us/graph/api/" + slug + "?view=" + (row.version === "beta" ? "graph-rest-beta" : "graph-rest-1.0");
}

// Rule groups in priority order: the first group naming any walked segment owns the row.
const groups: readonly (readonly [string, readonly string[]])[] = [
  ["migrations", ["solutions"]],
  ["user references", ["createdByUser", "lastModifiedByUser"]],
  ["information protection", ["informationProtection"]],
  ["sharing", ["permissions", "createLink"]],
  ["term store", ["termStore", "termStores"]],
  ["analytics", ["analytics", "activities", "getActivitiesByInterval()", "getActivitiesByInterval(startDateTime,endDateTime,interval)"]],
  ["recycle bin", ["recycleBin"]],
  ["pages", ["pages", "pageTemplates"]],
  ["schema", ["contentTypes", "columns", "externalColumns", "contentModels", "documentProcessingJobs",
    "getApplicableContentTypesForList(listId)", "getApplicableContentTypesForList"]],
  ["lists", ["lists", "items"]],
  ["followed sites", ["followedSites"]],
  ["sites", ["sites"]],
];

const MALFORMED = /^\/sites\/\{[^{}/]*\}\/lists\/\{[^{}/]*\}\/items\/\{[^{}/]*\}\/\{[^{}/]*\}$/;

// A set defines the taxonomy itself. A relation pins or reuses a term across
// hierarchies. Preserve each selector and every read, individual term edit,
// list field and content type task, including site collection collaboration.
function definitionChange(row: Source) {
  if (row.kind !== "operation" || !["v1.0", "beta"].includes(row.version) ||
      row.id !== row.version + ":" + row.operationId) return;
  const verb = row.method === "POST" ? "Create" : row.method === "PATCH" ? "Update" :
    row.method === "DELETE" ? "Delete" : undefined;
  if (!verb || row.body !== (row.method !== "DELETE")) return;
  const path = row.path.split("/").slice(1);
  const grouped = path[0] === "groups";
  const root = grouped ? "/groups/{group-id}/sites/{site-id}" : "/sites/{site-id}";
  const stores = row.version === "v1.0" ? [root + "/termStore", root + "/termStores/{store-id}"] :
    [root + "/termStore", "/termStore"];
  const store = stores.find(prefix => row.path.startsWith(prefix + "/"));
  if (!store) return;
  const group = grouped ? "/groups/{group-id1}" : "/groups/{group-id}";
  const set = ["/sets/{set-id}/parentGroup", group, ""].find(prefix =>
    row.path === store + prefix + "/sets" || row.path.startsWith(store + prefix + "/sets/"));
  if (set === undefined) return;
  const definition = store + set + "/sets";
  const object = definition + (set.endsWith("parentGroup") ? "/{set-id1}" : "/{set-id}");
  const location = row.method === "POST" ? definition : object;
  const names = path.filter(part => !ID.test(part));
  const last = names.pop();
  if (!last || row.operationId !== names.join(".") + "." + verb + last[0]?.toUpperCase() + last.slice(1)) return;
  const relation = row.method === "POST" ? "/relations" : "/relations/{relation-id}";
  const hierarchy = ["", "/children/{term-id}", "/terms/{term-id}",
    "/children/{term-id}/children/{term-id1}", "/terms/{term-id}/children/{term-id1}"];
  const kind = row.path === location ? "set" :
    hierarchy.some(tail => row.path === object + tail + relation) ? "relation" : undefined;
  if (!kind) return;
  const view = row.version === "beta" ? "graph-rest-beta" : "graph-rest-1.0";
  const parent = kind === "set" ? (set ? "group" : "store") : row.path === object + relation ? "set" : "term";
  return { kind, parent, decision: {
    evidence: "https://learn.microsoft.com/en-us/graph/api/resources/termstore-" + kind + "?view=" + view,
    reason: kind === "set" ? "Taxonomy definition management changes the term set itself." :
      "Taxonomy relationship management changes pin or reuse links between definitions.",
  } };
}

// Verify each exact navigation against its own pinned schemas and the resource
// definition in the same version. A similarly named method cannot stand in.
export function assertEvidence(input: Evidence) {
  assertVocabularies(input);
  assertPlacements(input);
  assertSiteNavigation(input);
  assertTermRoutes(input);
  assertGeneralTermRoutes(input);
  const { sources, models, resourcePages } = input;
  for (const row of sources) {
    if (row.topic !== "SharePoint") continue;
    const change = definitionChange(row);
    if (!change) continue;
    const { kind, parent } = change;
    const page = resourcePages?.get(row.version + ":resources/termstore-" + kind + ".md");
    const definition = kind === "set" ? "contains a collection of hierarchical terms" :
      "In a pin relationship, a term can be pinned under a different term in a different term set.";
    assert(page?.includes("Namespace: microsoft.graph.termStore") && page.includes(definition),
      "missing taxonomy definition for " + row.id);
    const model = models?.get(row.id);
    const type = "microsoft.graph.termStore." + kind;
    const body = row.method === "DELETE" ? undefined : type;
    assert(model && model.parent === "microsoft.graph.termStore." + parent && model.request === body &&
      model.response === body && model.target === type + (row.method === "POST" ? "CollectionResponse" : ""),
      "unexpected taxonomy model for " + row.id);
  }
}

function resolve(row: Source): { group: string; family: Family } | undefined {
  if (row.topic !== "SharePoint" || row.path === null || row.method === null) return;
  const doc = row.kind === "documentation";
  if (doc && row.method === "DELETE" && row.documentation === "listitem-delete-permissions" && MALFORMED.test(row.path)) {
    return { group: "sharing", family: {
      task: "delete list item permission", target: "tenant > site > list > list item", effect: "remove access",
      status: "review", reason: why.malformed + "; " + why.template,
    } };
  }
  const walked = walk(row, row.path);
  const decision = walked && decide(row.method, walked.state);
  if (!walked || !decision) return;
  const [task, effect] = decision;
  const { state, segs, reasons } = walked;
  const group = groups.find(([, keys]) => keys.some(k => segs.includes(k)))?.[0];
  if (!group) return;
  const target = [walked.owner, ...walked.chain].join(" > ");
  const pages = doc ? [row.documentation] : row.documentation;
  const tenant = walked.owner === "tenant";
  let excluded: { reason: string; evidence: string } | undefined = group === "term store" ? definitionChange(row)?.decision : undefined;
  if (segs.includes("solutions")) {
    const slug = pages[0];
    if (slug) excluded = { reason: why.migration, evidence: slug };
    else reasons.add(why.migrationReview);
  }
  if (state.kind === "leaf" && state.seg === "sites" && state.parent === "") {
    const slug = state.key.startsWith("getAllSites") ? "site-getallsites" : state.key.startsWith("delta") ? "site-delta" : undefined;
    if (slug && tenant) excluded = { reason: why.appOnly, evidence: evidence(row, slug) };
    else if (slug) reasons.add(why.variant);
  }
  if (state.kind === "leaf" && (state.key === "archive" || state.key === "unarchive")) {
    const slug = "site-" + state.key;
    if (pages.includes(slug)) excluded = { reason: why.admin, evidence: slug };
    else reasons.add(why.adminVariant);
  }
  if (excluded) return { group, family: { task, target, effect, status: "excluded", ...excluded } };
  if (doc) reasons.add(why.template);
  else if (row.method !== "GET" && !row.documentation.length) reasons.add(why.generated);
  if (segs.includes("createdByUser") || segs.includes("lastModifiedByUser")) reasons.add(why.people);
  if (segs.includes("informationProtection")) reasons.add(why.protection);
  if (state.kind === "collection" && state.seg === "sites" && state.parent === "" && row.method === "POST") reasons.add(why.createSite);
  const family: Family = reasons.size ? { task, target, effect, status: "review", reason: [...reasons].join("; ") } : { task, target, effect };
  return { group, family };
}

export const area: Area = {
  topic: "SharePoint",
  rules: groups.map(([id]): Rule => ({ id, classify: row => {
    const resolved = resolve(row);
    return resolved?.group === id ? resolved.family : undefined;
  } })),
};

function selection(sourceId: string, reason: string, id?: string) {
  const transport = [...reads, ...pendingSiteReads].find(({ transport: t }) =>
    (!id || t.id === id) && (t.operationId === sourceId || t.version + ":" + t.operationId === sourceId))?.transport;
  assert(transport, "missing SharePoint read " + sourceId);
  const omission = transport.operationId === sourceId;
  return {
    ...transport, kind: omission ? "omission" as const : "selected" as const, sourceId, transportId: transport.id,
    path: omission ? transport.path.replace(/\{[\w-]+\}/g, "{}") : transport.path, reason,
  };
}

// These pairs were checked on both pins. Neither grouped routes nor other selectors
// (in particular /groups and /users) are interchangeable with the reviewed target.
function pair(stable: string, beta: string, reason: string, title?: "sharepoint.items.title"): Resolution[] {
  const chosen = selection(stable, reason, title && "sharepoint.items.get");
  const primary = title ? { ...chosen, siblings: [
    selection(stable, "Read only the expanded Title field with separate authorization and the same item reference.", title),
  ] } : chosen;
  assert.equal(chosen.version, "v1.0");
  assert.equal(beta, stable.replace(/^v1\.0:/, "beta:"));
  return [primary, { ...chosen, version: "beta", sourceId: beta, kind: "alternate",
    reason: reason + " Both versions have the same path, " + chosen.scope + " grant, metadata and page controls." }];
}

function titleChange(): Resolution {
  const contract = changes.find(c => c.operation.op === "sharepoint.items.rename");
  assert(contract);
  const { transport, preflights } = contract;
  const [list, item] = preflights;
  assert(list && item && preflights.length === 2);
  return {
    ...transport, kind: "selected", sourceId: "v1.0:sites.lists.items.UpdateFields",
    transportId: transport.id, familyEffect: "update",
    reason: "Update only the editable plain text Title field on a verified generic list item with its exact If-Match tag.",
    preflights: [
      { ...list, sourceId: "v1.0:sites.GetLists", transportId: list.id,
        reason: "Verify site, list, template, visibility and editable Title column metadata." },
      { ...item, sourceId: "v1.0:sites.lists.GetItems", transportId: item.id,
        reason: "Bind the nested item identity, current title and strong entity tag for approval." },
    ],
  };
}

function createItem(): Resolution {
  const contract = changes.find(c => c.operation.op === "sharepoint.items.create");
  assert(contract);
  const { transport, preflights } = contract;
  const [list] = preflights;
  assert(list && preflights.length === 1);
  return {
    ...transport, kind: "selected", sourceId: "v1.0:sites.lists.CreateItems",
    transportId: transport.id, familyEffect: "create",
    reason: "Create a single list item with only fields.Title after reviewing the verified destination and its schema.",
    preflights: [
      { ...list, sourceId: "v1.0:sites.GetLists", transportId: list.id,
        reason: "Require the selected visible generic list and an editable single-line Title column." },
    ],
  };
}

function withBranch(proof: Resolution): Resolution {
  if (proof.kind !== "selected") return proof;
  const sibling = heldBranchReads.find(read => proof.sourceId === "v1.0:" + read.transport.operationId);
  if (!sibling) return proof;
  const t = sibling.transport;
  return { ...proof, siblings: [{ ...t, kind: "selected", sourceId: proof.sourceId, transportId: t.id,
    reason: "Keep the selected site's verified set and the protected term from its child listing. No endpoint of a relation is followed." }] };
}

const siteResolutions: readonly Resolution[] = [
  ...groupSiteSelections,
  ...siteNavigationSelections,
  createItem(),
  titleChange(),
  ...pair("v1.0:me.ListFollowedSites", "beta:me.ListFollowedSites",
    "Use the signed-in user’s follows and require matching tenant and site identifiers."),
  ...pair("v1.0:api/site-get.md#GET /sites/root", "beta:api/site-get.md#GET /sites/root",
    "The documented root selector requires no supplied hostname and returns one tenant-verified site."),
  ...pair("v1.0:sites.site.ListSite", "beta:sites.site.ListSite",
    "Require a keyword search, verify the tenant and recheck the chosen site before navigation. No site enumeration."),
  ...pair("v1.0:sites.site.GetSite", "beta:sites.site.GetSite",
    "Verify the complete site ID from search, followed, root or subsite reads against site and tenant data."),
  ...pair("v1.0:sites.ListSites", "beta:sites.ListSites",
    "Read immediate child sites under the verified parent and check each tenant."),
  selection("beta:api/sitesettings-get.md#GET /sites/{}/settings",
    "The beta site settings request exposes the selected site’s language and time zone."),
  ...pair("v1.0:sites.ListLists", "beta:sites.ListLists",
    "Use list template metadata to distinguish libraries without expanding items or system lists."),
  ...pair("v1.0:sites.GetLists", "beta:sites.GetLists",
    "Get one list by its reference from the same site, with no list-title selector."),
  ...pair("v1.0:sites.lists.ListItems", "beta:sites.lists.ListItems",
    "Bound the default item page locally and omit field expansions and unsupported query options."),
  ...pair("v1.0:sites.lists.GetItems", "beta:sites.lists.GetItems",
    "Read one matching numeric list item with its dates and content type name only.", "sharepoint.items.title"),
  ...pair("v1.0:sites.lists.items.ListVersions", "beta:sites.lists.items.ListVersions",
    "List version times within the selected item, preserving the full site and list ancestry."),
  ...pair("v1.0:sites.lists.items.GetVersions", "beta:sites.lists.items.GetVersions",
    "Check one dotted version label against its original list item and omit historical values."),
  ...pair("v1.0:sites.lists.items.ListDocumentSetVersions", "beta:sites.lists.items.ListDocumentSetVersions",
    "Read document set capture metadata without captured files, users or comments."),
  ...pair("v1.0:sites.lists.items.GetDocumentSetVersions", "beta:sites.lists.items.GetDocumentSetVersions",
    "Check a document set snapshot by its own numeric reference under the original item."),
  ...pair("v1.0:sites.ListPages", "beta:sites.ListPages",
    "The base page collection supplies page titles, layouts and dates without canvas content."),
  ...pair("v1.0:sites.GetPages", "beta:sites.GetPages",
    "Check an exact base page ID from this site’s page collection."),
  ...pair("v1.0:api/sitepage-list.md#GET /sites/{}/pages/microsoft.graph.sitePage",
    "beta:api/sitepage-list.md#GET /sites/{}/pages/microsoft.graph.sitePage",
    "Use the documented sitePage cast to include promotion and comment flags."),
  ...pair("v1.0:api/sitepage-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage",
    "beta:api/sitepage-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage",
    "Check the page ID behind the sitePage cast without expanding the canvas."),
  selection("beta:api/newslinkpage-list.md#GET /sites/{}/pages/microsoft.graph.newsLinkPage",
    "The beta newsLinkPage cast identifies news links without returning destination URLs."),
  selection("beta:api/newslinkpage-get.md#GET /sites/{}/pages/{}/microsoft.graph.newsLinkPage",
    "Check the selected news link ID under the beta cast and return only page metadata."),
  selection("beta:api/pagetemplate-list.md#GET /sites/{}/pageTemplates/microsoft.graph.pageTemplate",
    "The beta pageTemplate cast exposes template names and layouts without web parts."),
  selection("beta:api/pagetemplate-get.md#GET /sites/{}/pageTemplates/{}/microsoft.graph.pageTemplate",
    "Verify the template ID under the same site and beta cast without returning content."),
  ...pair("v1.0:sites.ListColumns", "beta:sites.ListColumns",
    "List site column names and requirements without requesting hidden columns."),
  ...pair("v1.0:sites.GetColumns", "beta:sites.GetColumns",
    "Check choice labels, text limits and indexing on one site column without term navigation."),
  ...pair("v1.0:sites.lists.ListColumns", "beta:sites.lists.ListColumns",
    "List field definitions under the selected list without reading field values."),
  ...pair("v1.0:sites.lists.GetColumns", "beta:sites.lists.GetColumns",
    "Check choices, text limits and indexing for a column bound to this list, without item values."),
  ...pair("v1.0:sites.ListContentTypes", "beta:sites.ListContentTypes",
    "Read content type names and modification flags in the selected site."),
  ...pair("v1.0:sites.GetContentTypes", "beta:sites.GetContentTypes",
    "Check one site type from that site’s own content type collection."),
  ...pair("v1.0:sites.lists.ListContentTypes", "beta:sites.lists.ListContentTypes",
    "List content type names and modification flags within one list."),
  ...pair("v1.0:sites.lists.GetContentTypes", "beta:sites.lists.GetContentTypes",
    "Check one list type with matching list and site references."),
  ...pair("v1.0:sites.contentTypes.ListColumns", "beta:sites.contentTypes.ListColumns",
    "List only column definitions for the selected site content type."),
  ...pair("v1.0:sites.contentTypes.GetColumns", "beta:sites.contentTypes.GetColumns",
    "Verify choices, text limits and term settings for one column of the selected site content type."),
  ...pair("v1.0:sites.lists.contentTypes.ListColumns", "beta:sites.lists.contentTypes.ListColumns",
    "Read definitions from a list content type under its list and site."),
  ...pair("v1.0:sites.lists.contentTypes.GetColumns", "beta:sites.lists.contentTypes.GetColumns",
    "Check choices, text limits and term settings for a column bound to this list type, list and site."),
  ...pair("v1.0:api/horizontalsection-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections",
    "beta:api/horizontalsection-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections",
    "List the selected page’s horizontal sections without expanding web parts."),
  ...pair("v1.0:api/horizontalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}",
    "beta:api/horizontalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}",
    "Check the section ID and layout under its page and site."),
  ...pair("v1.0:api/horizontalsectioncolumn-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns",
    "beta:api/horizontalsectioncolumn-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns",
    "Read section column widths under a verified horizontal section."),
  ...pair("v1.0:api/horizontalsectioncolumn-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}",
    "beta:api/horizontalsectioncolumn-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}",
    "Check a page column on its full site, page and section path."),
  ...pair("v1.0:api/verticalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection",
    "beta:api/verticalsection-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection",
    "Check only the vertical section’s emphasis on the selected site page."),
  ...pair("v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webparts",
    "beta:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webparts",
    "List web parts on the selected site page, keeping HTML and configuration out of the result."),
  ...pair("v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection/webparts",
    "beta:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/verticalSection/webparts",
    "Keep vertical section results separate from page-wide web part IDs and indexes."),
  ...pair("v1.0:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}/webparts",
    "beta:api/webpart-list.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/canvasLayout/horizontalSections/{}/columns/{}/webparts",
    "Keep each column’s web parts bound to the selected site, page, section and column."),
  ...pair("v1.0:api/webpart-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}",
    "beta:api/webpart-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}",
    "Get one web part by verified page-wide ID, never by section index."),
  ...pair("v1.0:api/webpart-getposition.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}/getPositionOfWebPart",
    "beta:api/webpart-getposition.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}/getPositionOfWebPart",
    "Read placement only for the verified page-wide web part without treating coordinates as references."),
  selection("v1.0:sites.lists.items.GetDriveItem",
    "Use the existing site permission for file metadata. Require local tenant, site collection, web, list and item IDs."),
  selection("v1.0:api/itemactivity-list.md#GET /sites/{}/lists/{}/activities",
    "Read only activity times for this list. The documented request allows no query options. Cap each page locally."),
  selection("v1.0:api/itemactivity-list.md#GET /sites/{}/lists/{}/items/{}/activities",
    "Keep the site, list and item references. Read only activity times, with the same local cap and no query options."),
  selection("v1.0:sites.analytics.GetAllTime",
    "Use the selected site's all-time aggregate with counts and data quality flags. Do not return activities or identities."),
  selection("v1.0:sites.analytics.GetLastSevenDays",
    "Use this site's seven-day aggregate without individual activities, custom intervals or item analytics."),
  ...pair("v1.0:sites.ListOperations", "beta:sites.ListOperations",
    "Read progress on this site without operation results, error details or URLs."),
  ...pair("v1.0:sites.lists.ListOperations", "beta:sites.lists.ListOperations",
    "Read progress for this list without links or resource identifiers."),
  ...pair("v1.0:sites.GetTermStore", "beta:sites.GetTermStore",
    "Read language settings only through the verified site’s term store."),
  selection("v1.0:sites.termStore.ListGroups", "The site-scoped request lists visible term group names and scopes."),
  ...pair("v1.0:sites.termStore.GetGroups", "beta:sites.termStore.GetGroups",
    "Require a group issued for the selected site before checking its name and scope."),
  selection("v1.0:sites.termStore.groups.ListSets", "Read localized set names within a group verified on this site."),
  ...pair("v1.0:sites.termStore.GetSets", "beta:sites.termStore.GetSets",
    "Recheck the site’s term set and original group before issuing a site-scoped set reference."),
  selection("v1.0:sites.termStore.sets.ListChildren",
    "List localized labels for terms immediately under the verified set on this site."),
  ...termSelections.map(withBranch),
  ...generalTermSelections,
  withBranch(selection("v1.0:sites.termStore.sets.terms.ListChildren",
    "Read child labels only within one top-level term of this site’s selected set.")),
  selection("v1.0:sites.termStore.sets.ListRelations",
    "Read pin and reuse types under this site’s selected set without linked resources."),
  withBranch(selection("v1.0:sites.termStore.sets.terms.ListRelations",
    "Read relationship types for a selected term under its verified site and set.")),
];

export const resolutions: readonly Resolution[] = siteResolutions.map(withSiteNavigation).map(withVocabularies);
