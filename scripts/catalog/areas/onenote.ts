import { locationMediaReads, locationReads } from "../../../packages/graph/src/reads/onenote-locations.ts";
import { ownRecent } from "../provenance-self.ts";
import { changes } from "../../../packages/graph/src/changes/onenote.ts";
import { reads, resourceReads } from "../../../packages/graph/src/reads/onenote.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Family, Rule, Source } from "../families.ts";

const ID = "\\{[^{}/]*\\}";
const BY_PATH = "/getByPath\\(path='" + ID + "'\\)";
const isId = (segment: string) => new RegExp("^" + ID + "$").test(segment);

// Keep target classification separate even for a provably self-only function.
const prefixes: readonly (readonly [string, string])[] = [
  ["/me", "own OneNote"],
  ["/users/" + ID, "OneNote of user by ID"],
  ["/groups/" + ID, "OneNote of group by ID"],
  ["/sites/" + ID, "OneNote of site by ID"],
  ["/sites/" + ID + BY_PATH, "OneNote of site by ID, then site by path"],
  ["/groups/" + ID + "/sites/" + ID, "OneNote of group site by ID"],
  ["/groups/" + ID + "/sites/" + ID + BY_PATH, "OneNote of group site by ID, then site by path"],
];
const owners = prefixes.map(([prefix, owner]): readonly [RegExp, string] => [new RegExp("^" + prefix + "/onenote(?=/|$)"), owner]);

type Container = { one: string; many: string; parents: readonly string[] };
const containers = new Map<string, Container>([
  ["notebooks", { one: "notebook", many: "notebooks", parents: ["root"] }],
  ["sectionGroups", { one: "section group", many: "section groups", parents: ["root", "notebook", "section group"] }],
  ["sections", { one: "section", many: "sections", parents: ["root", "notebook", "section group"] }],
  ["pages", { one: "page", many: "pages", parents: ["root", "section"] }],
  ["resources", { one: "resource", many: "resources", parents: ["root"] }],
  ["operations", { one: "operation", many: "operations", parents: ["root"] }],
]);
// segment after a collection, mapped to the collections that accept it
const collectionLeaves = new Map<string, readonly string[]>([
  ["$count", [...containers.keys()]],
  ["getNotebookFromWebUrl", ["notebooks"]],
  ["GetNotebookFromWebUrl", ["notebooks"]],
  ["getRecentNotebooks(includePersonalNotebooks)", ["notebooks"]],
]);
// segment after an entity, mapped to the entities that accept it
const entityLeaves = new Map<string, readonly string[]>([
  ["parentNotebook", ["section group", "section", "page"]],
  ["parentSectionGroup", ["section group", "section"]],
  ["parentSection", ["page"]],
  ["content", ["page", "resource"]],
  ["preview()", ["page"]],
  ["onenotePatchContent", ["page"]],
  ["copyNotebook", ["notebook"]],
  ["copyToNotebook", ["section"]],
  ["copyToSectionGroup", ["section"]],
  ["copyToSection", ["page"]],
]);

const why = {
  generated: "generated write has no matching reference page",
  read: "generated read has no matching reference page",
  template: "reference request has no OpenAPI template in this version",
  spelling: "reference request spells the action differently from the OpenAPI operation and no equivalence is assumed",
  patchAction: "OpenAPI action differs from the documented PATCH content request and no equivalence is assumed",
};
// collection creates with a matching reference page, as collection@parent
const documentedCreates = new Set([
  "notebooks@root", "sectionGroups@notebook", "sectionGroups@section group", "sections@notebook", "sections@section group",
  "pages@root", "pages@section",
]);

type Decision = readonly [group: string, task: string, effect: string, reasons: readonly string[]];
type End =
  | { kind: "root" }
  | { kind: "collection"; key: string; container: Container; parent: string }
  | { kind: "entity"; container: Container }
  | { kind: "leaf"; key: string; of: Container; collection: boolean };

const collectionActions = new Map<string, (of: Container) => Decision>([
  ["GET $count", of => ["collections", "count " + of.many, "read", []]],
  ["POST getNotebookFromWebUrl", () => ["lookups", "get notebook from web URL", "read", []]],
  ["POST GetNotebookFromWebUrl", () => ["lookups", "get notebook from web URL", "read", [why.spelling]]],
  ["GET getRecentNotebooks(includePersonalNotebooks)", () => ["lookups", "list recent notebooks", "read", []]],
]);
const entityActions = new Map<string, (of: Container) => Decision>([
  ["GET parentNotebook", of => ["navigation", "get parent notebook of " + of.one, "read", []]],
  ["GET parentSectionGroup", of => ["navigation", "get parent section group of " + of.one, "read", []]],
  ["GET parentSection", of => ["navigation", "get parent section of " + of.one, "read", []]],
  ["GET content", of => ["content", "get " + of.one + " content", "read", []]],
  ["PATCH content", of => ["content", "update " + of.one + " content", "update content", of.one === "page" ? [] : [why.generated]]],
  ["PUT content", of => ["content", "replace " + of.one + " content", "replace content", [why.generated]]],
  ["DELETE content", of => ["content", "delete " + of.one + " content", "delete content", [why.generated]]],
  ["GET preview()", () => ["content", "get page preview", "read", [why.read]]],
  ["POST onenotePatchContent", () => ["content", "update page content", "update content", [why.patchAction]]],
  ["POST copyNotebook", () => ["copies", "copy notebook", "copy", []]],
  ["POST copyToNotebook", () => ["copies", "copy section to notebook", "copy", []]],
  ["POST copyToSectionGroup", () => ["copies", "copy section to section group", "copy", []]],
  ["POST copyToSection", () => ["copies", "copy page to section", "copy", []]],
]);

function locate(row: Source) {
  if (row.topic !== "OneNote" || row.path === null || row.method === null) return;
  for (const [pattern, owner] of owners) {
    const match = pattern.exec(row.path);
    if (match) return { owner, method: row.method, tail: row.path.slice(match[0].length) };
  }
}

function parse(tail: string) {
  const chain: string[] = [];
  let end: End = { kind: "root" };
  for (const segment of tail.split("/").slice(1)) {
    if (end.kind === "leaf") return;
    if (end.kind === "collection") {
      if (isId(segment)) {
        chain.push(end.container.one);
        end = { kind: "entity", container: end.container };
        continue;
      }
      const key = segment.replace(/=\{[^{}]*\}/g, "");
      if (!collectionLeaves.get(key)?.includes(end.key)) return;
      end = { kind: "leaf", key, of: end.container, collection: true };
      continue;
    }
    const parent: string = end.kind === "root" ? "root" : end.container.one;
    const container = containers.get(segment);
    if (container) {
      if (!container.parents.includes(parent)) return;
      end = { kind: "collection", key: segment, container, parent };
      continue;
    }
    if (end.kind === "root" || !entityLeaves.get(segment)?.includes(parent)) return;
    end = { kind: "leaf", key: segment, of: end.container, collection: false };
  }
  return { chain, end };
}

function decide(method: string, end: End): Decision | undefined {
  switch (end.kind) {
    case "root":
      if (method === "GET") return ["root", "get OneNote root", "read", []];
      if (method === "PATCH") return ["root", "update OneNote root", "update", [why.generated]];
      if (method === "DELETE") return ["root", "delete OneNote root", "delete", [why.generated]];
      return;
    case "collection": {
      const { one, many } = end.container;
      if (method === "GET") {
        return ["collections", "list " + many, "read", end.key === "resources" || end.key === "operations" ? [why.read] : []];
      }
      if (method === "POST") {
        return ["collections", "create " + one, "create", documentedCreates.has(end.key + "@" + end.parent) ? [] : [why.generated]];
      }
      return;
    }
    case "entity": {
      const { one } = end.container;
      if (method === "GET") return ["items", "get " + one, "read", []];
      if (method === "PATCH") return ["items", "update " + one, "update", [why.generated]];
      if (method === "DELETE") return ["items", "delete " + one, "delete", one === "page" ? [] : [why.generated]];
      return;
    }
    case "leaf":
      return (end.collection ? collectionActions : entityActions).get(method + " " + end.key)?.(end.of);
  }
}

function resolve(row: Source) {
  const located = locate(row);
  const parsed = located && parse(located.tail);
  const decision = located && parsed && decide(located.method, parsed.end);
  if (!located || !parsed || !decision) return;
  const [group, task, effect, base] = decision;
  const reasons = row.kind === "documentation" ? [...base, why.template] : base;
  const target = [located.owner, ...parsed.chain].join(" > ");
  const family: Family = reasons.length ? { task, target, effect, status: "review", reason: reasons.join("; ") } : { task, target, effect };
  return { group, family };
}

const groups = ["root", "collections", "items", "lookups", "navigation", "content", "copies"];
export const area: Area = {
  topic: "OneNote",
  rules: groups.map((id): Rule => ({ id, classify: row => {
    const resolved = resolve(row);
    return resolved?.group === id ? resolved.family : undefined;
  } })),
};

// Pin the two source rows independently. Never infer support for a grouped
// navigation, a different principal, or a content endpoint from these routes.
function pair(op: string, selected: string, alternate: string, boundary: string, betaPage?: string): Resolution[] {
  const read = reads.find(entry => entry.operation.op === op);
  const shared = reads.find(entry => entry.transport.scope === "Notes.Read.All" &&
    entry.transport.operationId === read?.transport.operationId);
  if (!read || !shared) throw new Error("Missing OneNote contract " + op);
  const { transport } = read;
  const evidence = {
    transportId: op, method: "GET", path: transport.path, target: "me", effect: "read", scope: "Notes.Read",
    authority: op, projection: transport.projection, paging: transport.paging, preconditions: transport.preconditions,
  };
  return [
    {
      ...evidence, sourceId: selected, kind: "selected", version: "v1.0", documentation: transport.documentation,
      reason: "The documented /me GET supports delegated Notes.Read. " + boundary,
      siblings: [{
        ...shared.transport, sourceId: selected, kind: "selected", transportId: shared.transport.id,
        reason: "The same GET supports Notes.Read.All with a separate reader or contributor hierarchy and isolated references.",
      }],
    },
    {
      ...evidence, sourceId: alternate, kind: "alternate", version: "beta", documentation: betaPage ?? transport.documentation,
      reason: "Beta has the same /me GET, Notes.Read scope, fields, paging and reference checks. " + boundary,
    },
  ];
}

function pageResource(): Resolution {
  const [owner, shared] = resourceReads;
  if (!owner || !shared) throw new Error("Missing OneNote resource contract");
  const sourceId = "v1.0:me.onenote.GetResourcesContent";
  return {
    ...owner.transport, transportId: owner.right.id, sourceId, kind: "selected",
    reason: "The OneNote output HTML guide identifies object and image resource endpoints. Only a protected owner page can supply the ID for this bounded GET.",
    siblings: [{
      ...shared.transport, transportId: shared.right.id, sourceId, kind: "selected",
      reason: "Notes.Read.All requires a separate shared notebook, section and page chain. Check the shared role and page again before returning content.",
    }],
  };
}

function pageText(): Resolution {
  const read = reads.find(entry => entry.operation.op === "onenote.text");
  const shared = reads.find(entry => entry.operation.op === "onenote.sharedText");
  if (!read || !shared) throw new Error("Missing page text contract");
  return {
    ...read.transport, transportId: "onenote.text", sourceId: "v1.0:me.onenote.GetPagesContent", kind: "selected",
    siblings: [{
      ...shared.transport, sourceId: "v1.0:me.onenote.GetPagesContent", kind: "selected", transportId: "onenote.sharedText",
      reason: "The page-get content template also supports Notes.Read.All. Shared page text requires a distinct shared-in page reference.",
    }],
    reason: "The page-get content template documents this GET with Notes.Read. Only a listed page reference can request bounded HTML for local plain text extraction.",
  };
}

function pageChange(op: "onenote.createPage" | "onenote.appendPage"): Resolution {
  const change = changes.find(entry => entry.operation.op === op);
  const read = change?.preflights[0];
  if (!change || !read) throw new Error("Missing OneNote preflight " + op);
  const create = op === "onenote.createPage";
  return {
    ...change.transport, transportId: op, kind: create ? "selected" : "omission",
    sourceId: create ? "v1.0:me.onenote.sections.CreatePages" : "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content",
    path: create ? "/me/onenote/sections/{onenoteSection-id}/pages" : "/me/onenote/pages/{}/content",
    familyEffect: create ? "create" : "update content",
    reason: create
      ? "The section page POST accepts a complete HTML document. Only the approved title and paragraph enter a fixed escaped template."
      : "The page-update PATCH and patchContentCommand document an append to body. Only an escaped paragraph is permitted.",
    preflights: [{
      ...read, transportId: read.id, sourceId: create ? "v1.0:me.onenote.GetSections" : "v1.0:me.onenote.GetPages",
      reason: "Check the selected ID, parent notebook, Owner role, audience and modification time again before submission.",
    }],
  };
}

function containerChange(op: "onenote.createNotebook" | "onenote.createSection" | "onenote.createSectionGroup", sourceId: string): Resolution {
  const change = changes.find(entry => entry.operation.op === op);
  if (!change) throw new Error("Missing OneNote change " + op);
  return {
    ...change.transport, transportId: op, kind: "selected", sourceId, familyEffect: "create",
    reason: op === "onenote.createNotebook"
      ? "The notebook POST accepts a display name at the signed-in user’s default OneNote location. No destination or sharing settings are accepted."
      : "The documented notebook child POST accepts a display name. Only a notebook listed under the Owner role is eligible.",
    preflights: change.preflights.map(read => ({
      ...read, transportId: read.id, sourceId: "v1.0:me.onenote.GetNotebooks",
      reason: "Check the notebook ID, Owner role, sharing status, name and modification time before approval and again before submission.",
    })),
  };
}

function locationProofs(): Resolution[] {
  const result: Resolution[] = [];
  for (const { transport } of locationReads) {
    const boundary = transport.target === "groups" ? "Check direct group membership before and after the read."
      : transport.target === "sites" ? "Match the selected nonpersonal site, tenant, collection and web before and after the read."
      : transport.id === ownRecent.authority ? "Use the signed-in recent list only, with the explicit personal notebook flag."
      : "This separately authorized list spans accessible notebooks, including notebooks shared with the signed-in user.";
    for (const version of ["v1.0", "beta"] as const) {
      const documentation = version === "beta" && transport.documentation === "onenotesection-get" ? "section-get" : transport.documentation;
      const { id, operationId, ...contract } = transport;
      const proof = { ...contract, transportId: id, sourceId: version + ":" + operationId,
        documentation, version, reason: "The documented GET supports delegated Notes.Read.All. " + boundary };
      result.push({ ...proof, kind: version === "beta" ? "alternate" : "selected" });
      if (transport.id === ownRecent.authority) result.push({
        ...proof, kind: "alias", sourceId: version + ":" + ownRecent.user, target: "users", path: ownRecent.alias,
        reason: "The recent notebook reference explicitly limits the user ID to the token subject. Only the signed-in route is used.",
      });
    }
  }
  return result;
}

export const resolutions: readonly Resolution[] = [
  ...locationProofs(),
  ...locationMediaReads.map(({ transport }): Resolution => ({
    ...transport, transportId: transport.id, sourceId: "v1.0:" + transport.operationId, kind: "selected",
    reason: "Match the protected page, parents, revision and audience at the selected " +
      (transport.target === "groups" ? "group" : "site") + " before and after reading " +
      (transport.documentation === "resource-get" ? "one bounded typed resource referenced in the page." :
        "bounded plain text using the documented relative page content endpoint."),
  })),
  containerChange("onenote.createNotebook", "v1.0:me.onenote.CreateNotebooks"),
  containerChange("onenote.createSection", "v1.0:me.onenote.notebooks.CreateSections"),
  containerChange("onenote.createSectionGroup", "v1.0:me.onenote.notebooks.CreateSectionGroups"),
  pageChange("onenote.createPage"),
  pageChange("onenote.appendPage"),
  pageText(),
  pageResource(),
  ...pair("onenote.notebooks", "v1.0:me.onenote.ListNotebooks", "beta:me.onenote.ListNotebooks",
    "Filter and verify Owner on each notebook before issuing references, regardless of the sharing flag."),
  ...pair("onenote.notebook", "v1.0:me.onenote.GetNotebooks", "beta:me.onenote.GetNotebooks",
    "Match the selected notebook ID and recheck Owner before returning metadata."),
  ...pair("onenote.notebookGroups", "v1.0:me.onenote.notebooks.ListSectionGroups", "beta:me.onenote.notebooks.ListSectionGroups",
    "Match each section group’s parentNotebook to the listed notebook."),
  ...pair("onenote.childGroups", "v1.0:me.onenote.sectionGroups.ListSectionGroups", "beta:me.onenote.sectionGroups.ListSectionGroups",
    "Match each nested group’s parentSectionGroup to the selected group."),
  ...pair("onenote.group", "v1.0:me.onenote.GetSectionGroups", "beta:me.onenote.GetSectionGroups",
    "Match the unique ID of a group reached through the notebook hierarchy."),
  ...pair("onenote.notebookSections", "v1.0:me.onenote.notebooks.ListSections", "beta:me.onenote.notebooks.ListSections",
    "Match each section’s parentNotebook to the listed notebook."),
  ...pair("onenote.groupSections", "v1.0:me.onenote.sectionGroups.ListSections", "beta:me.onenote.sectionGroups.ListSections",
    "Match each section’s parentSectionGroup to the selected group."),
  ...pair("onenote.section", "v1.0:me.onenote.GetSections", "beta:me.onenote.GetSections",
    "Both section references return onenoteSection by its unique ID despite the page name change.", "section-get"),
  ...pair("onenote.pages", "v1.0:me.onenote.sections.ListPages", "beta:me.onenote.sections.ListPages",
    "Match parentSection before releasing page titles and modification times."),
  ...pair("onenote.page", "v1.0:me.onenote.GetPages", "beta:me.onenote.GetPages",
    "Only the selected page’s metadata route is covered. Content and resources remain separate."),
];
