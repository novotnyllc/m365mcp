import type { Area, Family, Rule, Source } from "../families.ts";

const ID = "\\{[^{}/]*\\}";
const BY_PATH = "/getByPath\\(path='" + ID + "'\\)";
const isId = (segment: string) => new RegExp("^" + ID + "$").test(segment);

// Owner selectors stay separate targets: no selector is treated as an alias of another.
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
