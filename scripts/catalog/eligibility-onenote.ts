import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { assertSurvivingTasks, verifyRoutes } from "./eligibility-routes.ts";

// OneNote publishes a PATCH of commands at /content and DELETE of the page.
// Keep both distinct operations in the ledger, even when the generated stream
// methods are reached below a notebook, section group or section.
const owners = ["/me", "/users/{}", "/groups/{}", "/sites/{}"];
const routes = new Map<string, string>();
const sources = new Set<string>();
const updates = new Map<string, string>();
const resourceTasks = new Map<string, readonly string[]>();
const counterparts = new Set<string>();
const groupSite = "/groups/{group-id}/sites/{site-id}";
const site = "/sites/{site-id}";
const section = "/sections/{onenoteSection-id}";
const notebook = "/notebooks/{notebook-id}";
const sectionGroup = "/sectionGroups/{sectionGroup-id}";
for (const version of ["v1.0", "beta"]) {
  for (const owner of owners) {
    counterparts.add(version + ":api/page-update.md#PATCH " + owner + "/onenote/pages/{}/content");
    counterparts.add(version + ":" + owner.split("/")[1] + ".onenote.DeletePages");
  }
  for (const owner of ["/me", "/users/{user-id}", "/groups/{group-id}", site, groupSite]) {
    const root = owner.split("/").filter(s => s && !s.startsWith("{")).join(".") + ".onenote";
    const resourceId = version + ":" + root + ".UpdateResourcesContent";
    updates.set(version + " PUT " + owner + "/onenote/resources/{onenoteResource-id}/content", resourceId);
    resourceTasks.set(resourceId, [version + ":" + root + ".GetResourcesContent"]);
    for (const parent of ["", section, sectionGroup + section, notebook + section, notebook + sectionGroup + section]) {
      const prefix = owner + "/onenote" + parent;
      const op = prefix.split("/").filter(s => s && !s.startsWith("{")).join(".");
      const path = prefix + "/pages/{onenotePage-id}/content";
      const update = version + ":" + op + ".UpdatePages";
      updates.set(version + " PATCH " + prefix + "/pages/{onenotePage-id}", update);
      sources.add(update);
      for (const method of owner === site ? ["PUT"] : ["PUT", "DELETE"]) {
        const id = version + ":" + op + (method === "PUT" ? ".UpdatePagesContent" : ".DeletePagesContent");
        routes.set(version + " " + method + " " + path, id);
        sources.add(id);
      }
    }
  }
}
verifyRoutes(updates, "ea45387648d93bd9a0712db476d0e86b222f9961bb00224b4e0ee7d8fd5745cc");
verifyRoutes(routes, "f2d7d45d2e4a083e925a1bc8643e963d6b02111ebc581b7e378b4473b17800ce");

type Decision = { sourceId: string; kind: string; transportId?: string };
export function assertEligibleCounterparts(decisions: readonly Decision[]) {
  assertSurvivingTasks(decisions, resourceTasks);
  if (!decisions.some(d => d.kind === "excluded" && sources.has(d.sourceId))) return;
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  for (const id of counterparts) {
    const decision = byId.get(id);
    assert(decision && (decision.kind === "pending" || (decision.kind !== "excluded" && decision.transportId)),
      "missing supported OneNote page task " + id);
  }
}

const methods = [
  ["page-get", "GET", ""], ["page-update", "PATCH", "/content"],
  ["page-delete", "DELETE", ""], ["page-copytosection", "POST", "/copyToSection"],
] as const;

export function assertNoteUpdate(pages: ReadonlyMap<string, string>) {
  const update = pages.get("page-update");
  assert(update?.includes("In the request body, supply an array of [patchContentCommand](../resources/patchcontentcommand.md) objects") &&
    update.includes("this method returns a `204 No Content` response code.  No JSON data is returned for a PATCH request."),
  "review OneNote page update request and response");
}

// Exact body + response signatures from the pinned versions. PATCH models a
// JSON page in both directions. PUT accepts bytes and returns a JSON resource.
// Neither signature applies to the separately modeled command action.
const pageJson = "ff6fc6db7602941614c0071140c7584f87b1f85200f625d0fca01a5402d2663a";
const resourceJson = "0ef88cf7ec1260b5502e191e9454eb08a293951d91e9e80ee519ca7cba380fa6";

export function pageStream(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  if (row.kind !== "operation" || row.topic !== "OneNote" || row.documentation.length || row.scopes.length ||
      !input.resourcePages || !input.models || input.operationEvidence?.get(row.id)?.url) return;
  if (row.method === "GET" && !row.body && /\/parent(?:Notebook|Section|SectionGroup)$/.test(row.path)) {
    const gap = row.path.startsWith(groupSite) ? "The selected site does not prove its relationship to the named group."
      : row.selector === "users" ? "No protected user target establishes this notebook location."
      : row.selector === "me" ? "The role-specific item reads do not project these parent names."
      : "An item expansion does not verify all named ancestors of this path.";
    return { kind: "pending" as const, reason: "No direct delegated request for this parent navigation. " + gap };
  }
  const key = row.version + " " + row.method + " " + row.path;
  const update = updates.get(key) === row.id;
  if (!update && routes.get(key) !== row.id || documented.has(requestKey(row.version, row.method + " " + row.path))) return;
  const model = input.models.get(row.id);
  const type = "microsoft.graph.onenotePage";
  const put = row.method === "PUT";
  const { resource, api, exclusion, methods: inventory } = platformEvidence(input, row);
  if (update) {
    if (!input.groupSchemas || !input.apiRequests) return;
    assert(row.body && row.selector === row.path.split("/")[1] &&
      input.groupSchemas.get(row.id) === (put ? resourceJson : pageJson), "review OneNote mutation body and response " + row.id);
    assert.deepEqual(row.parameters, Array.from(row.path.matchAll(/\{([\w-]+)\}/g), m => m[1]),
      "review OneNote mutation selectors " + row.id);
    if (put) {
      const file = "microsoft.graph.onenoteResource";
      assert(model?.parent === file && !model.target && !model.request && model.response === file,
        "review OneNote resource replacement model " + row.id);
      const slug = row.version === "beta" ? "onenoteresource" : "resource";
      resource(slug, "getting a JSON representation of a resource object or a resource collection is not supported.");
      inventory(slug, "resource-get");
      const requests = owners.map(owner => "GET " + owner + "/onenote/resources/{}/content");
      assert.deepEqual(input.apiRequests.get(row.version + ":api/resource-get.md"), new Set(requests));
      api("resource-get", requests[0] ?? "", ["Notes.Read", "Notes.Read.All", "Notes.ReadWrite", "Notes.ReadWrite.All"]);
      return exclusion("The generated PUT returns a OneNote resource as JSON. OneNote explicitly disallows that representation and supports retrieving the binary stream.");
    }
    const parent = row.path.includes(section + "/pages/") ? "onenoteSection" : "onenote";
    assert(model?.parent === "microsoft.graph." + parent && model.target === type && model.request === type && model.response === type,
      "review OneNote page entity update model " + row.id);
  } else {
    assert(model?.parent === type && !model.target && !model.request && model.response === (put ? type : undefined),
      "review OneNote page stream model " + row.id);
  }
  const slug = row.version === "beta" ? "onenotepage" : "page";
  resource(slug, "|content|Stream|The page's HTML content.|",
    "[Update page](../api/page-update.md) | None |Update the HTML content of the page.",
    "[Delete page](../api/page-delete.md) | None |Delete the page.");
  const page = input.resourcePages.get(row.version + ":resources/" + slug + ".md");
  const tables = page?.replace(/<!--[\s\S]*?-->/g, "").split(/^## /m).filter(s => s.startsWith("Methods\n"));
  assert(tables?.length === 1 && tables[0], "missing OneNote page method inventory");
  const rows = tables[0].split("\n").map(s => s.trim()).filter(Boolean);
  assert(/^\| Method\s*\|/.test(rows[1] ?? "") && /^\|[:|-]+$/.test(rows[2] ?? ""), "review OneNote Methods table");
  assert.deepEqual(rows.slice(3).map(line => /^\|\[[^\]]+\]\(\.\.\/api\/([\w-]+)\.md\)/.exec(line)?.[1]),
    methods.map(([name]) => name), "changed OneNote page methods");
  const write = ["Notes.ReadWrite", "Notes.ReadWrite.All"];
  for (const [name, verb, suffix] of methods) {
    const selected: string[] = row.version === "v1.0" && name === "page-copytosection" ? owners.slice(0, 3) : owners;
    const requests: string[] = selected.map(owner => verb + " " + owner + "/onenote/pages/{}" + suffix);
    const key: string = row.version + ":api/" + name + ".md";
    assert.deepEqual(input.apiRequests?.get(key), new Set(requests), "review OneNote method targets " + key);
    api(name, requests[0] ?? "", verb === "GET" ? ["Notes.Read", "Notes.Read.All", ...write] :
      verb === "POST" ? ["Notes.Create", ...write] : write);
  }
  if (update) return exclusion("The generated PATCH takes and returns a JSON page. OneNote requires a command array at the page content endpoint and explicitly returns no JSON for a page update.");
  return exclusion(put
    ? "OneNote documents PATCH commands for page HTML. The generated PUT would replace the entire content stream."
    : "OneNote documents deleting the page itself. The generated DELETE targets its HTML stream separately.");
}
