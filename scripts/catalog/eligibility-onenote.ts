import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// OneNote publishes a PATCH of commands at /content and DELETE of the page.
// Keep both distinct operations in the ledger, even when the generated stream
// methods are reached below a notebook, section group or section.
const owners = ["/me", "/users/{}", "/groups/{}", "/sites/{}"];
const routes = new Map<string, string>();
const sources = new Set<string>();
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
    for (const parent of ["", section, sectionGroup + section, notebook + section, notebook + sectionGroup + section]) {
      const prefix = owner + "/onenote" + parent;
      const op = prefix.split("/").filter(s => s && !s.startsWith("{")).join(".");
      const path = prefix + "/pages/{onenotePage-id}/content";
      for (const method of owner === site ? ["PUT"] : ["PUT", "DELETE"]) {
        const id = version + ":" + op + (method === "PUT" ? ".UpdatePagesContent" : ".DeletePagesContent");
        routes.set(version + " " + method + " " + path, id);
        sources.add(id);
      }
    }
  }
}
verifyRoutes(routes, "f2d7d45d2e4a083e925a1bc8643e963d6b02111ebc581b7e378b4473b17800ce");

type Decision = { sourceId: string; kind: string; transportId?: string };
export function assertEligibleCounterparts(decisions: readonly Decision[]) {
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

export function pageStream(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  if (row.kind !== "operation" || row.topic !== "OneNote" || row.documentation.length || row.scopes.length ||
      routes.get(row.version + " " + row.method + " " + row.path) !== row.id || !input.resourcePages || !input.models) return;
  if (documented.has(requestKey(row.version, row.method + " " + row.path))) return;
  const model = input.models.get(row.id);
  const type = "microsoft.graph.onenotePage";
  const put = row.method === "PUT";
  assert(model?.parent === type && !model.target && !model.request && model.response === (put ? type : undefined),
    "review OneNote page stream model " + row.id);
  const { resource, api, exclusion } = platformEvidence(input, row);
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
  return exclusion(put
    ? "OneNote documents PATCH commands for page HTML. The generated PUT would replace the entire content stream."
    : "OneNote documents deleting the page itself. The generated DELETE targets its HTML stream separately.");
}
