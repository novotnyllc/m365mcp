import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence } from "./families.ts";

// The page-get operation spells the content example only for /me. Require
// the independent location root, relative endpoint, GET template, delegated
// scope, explicit path parameters and matching stream response for each root.
export function noteLocationLinks(file: (name: string) => string, evidence: Evidence) {
  const overview = file("onenote-api-overview.md");
  const page = file("../api/page-get.md");
  const attachment = file("../api/resource-get.md");
  const guide = file("../../../concepts/onenote-get-content.md");
  const html = file("../../../concepts/onenote-input-output-html.md");
  const scope = "Notes.Read.All";
  const key = "v1.0:api/page-get.md";
  const error = { $ref: "#/components/responses/error" };
  const stream = createHash("sha256").update(JSON.stringify([null, {
    "2XX": { content: { "application/octet-stream": { schema: { format: "binary", type: "string" } } },
      description: "Retrieved media content" }, "4XX": error, "5XX": error,
  }])).digest("hex");
  assert(overview.includes("following format for all calls to the OneNote API") &&
    overview.includes("https://graph.microsoft.com/{version}/{location}/onenote/") &&
    overview.includes("`v1.0` is for stable production code.") &&
    guide.includes("All GET requests start with the [service root URL](/graph/api/resources/onenote-api-overview#root-url)") &&
    guide.includes("`../pages/{page-id}/content[?includeIDs]`") &&
    guide.includes("`../resources/{resource-id}/$value`") &&
    file("page.md").includes("|content|Stream|The page's HTML content.|") &&
    html.includes("| data-fullres-src | The endpoint for the version of the image resource that was originally embedded in the page.") &&
    html.includes("| data | The endpoint for the file resource.") && evidence.pageScopes.get(key)?.includes(scope) &&
    evidence.pageScopes.get("v1.0:api/resource-get.md")?.includes(scope), "changed OneNote content or resource contract");
  return (["groups", "sites"] as const).map(target => {
    const selector = target === "groups" ? "group-id" : "site-id";
    const path = "/" + target + "/{" + selector + "}/onenote/";
    const template = "/" + target + "/{id}/onenote/";
    assert(overview.includes("https://graph.microsoft.com/{version}" + template + "{notebooks | sections | sectionGroups | pages}") &&
      page.split("\n").includes("GET " + template + "pages/{id}") &&
      attachment.split("\n").includes("GET " + template + "resources/{id}/content"), "missing OneNote location template");
    function media(name: string, entity: string, param: string) {
      const operationId = target + ".onenote." + name;
      const row = evidence.sources.find(s => s.id === "v1.0:" + operationId);
      assert(row?.kind === "operation" && row.topic === "OneNote" && row.method === "GET" && row.version === "v1.0" &&
        !row.body && row.selector === target && row.operationId === operationId && row.path === path + entity + "/{" + param + "}/content" &&
        evidence.groupSchemas?.get(row.id) === stream, "unverified OneNote stream");
      assert.deepEqual(row.parameters, [selector, param]);
      return row;
    }
    const resource = media("GetResourcesContent", "resources", "onenoteResource-id");
    assert(resource.documentation.includes("resource-get") && resource.scopes.includes(scope));
    const content = media("GetPagesContent", "pages", "onenotePage-id");
    assert(!content.documentation.length && !content.scopes.length, "review updated page content documentation");
    return { page: key, root: "v1.0:resources/onenote-api-overview.md", guide: "concepts/onenote-get-content.md",
      source: { ...content, documentation: ["page-get"], scopes: [scope] } };
  });
}
