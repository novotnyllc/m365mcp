import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import { assertNoteUpdate } from "./eligibility-onenote.ts";
import type { Evidence, Source } from "./families.ts";

const roots = ["/me", "/users/{}", "/groups/{}", "/sites/{}"];
const target = "/me/onenote/pages/{onenotePage-id}/content";
const model = "microsoft.graph.onenotePage";
const table = [
  "|content|Stream|The page's HTML content.|", "## Methods", "| Method | Return type | Description |", "|:--|:--|:--|",
  "|[Get page](../api/page-get.md) | Page | Read the page.|",
  "|[Update page](../api/page-update.md) | None |Update the HTML content of the page. |",
  "|[Delete page](../api/page-delete.md) | None |Delete the page. |",
  "|[Copy to section](../api/page-copytosection.md)| None |Copies the page to a section.|",
].join("\n");

function example(method: string) {
  const operationId = method === "PUT" ? "me.onenote.UpdatePagesContent" : "me.onenote.DeletePagesContent";
  const id = "beta:" + operationId;
  const row: Extract<Source, {kind: "operation"}> = {
    id, operationId, path: target, method, kind: "operation", topic: "OneNote", version: "beta", subgroup: "content",
    selector: "me", body: method === "PUT", unusual: false, grouped: [], documentation: [], scopes: [], parameters: [],
  };
  const write = ["Notes.ReadWrite", "Notes.ReadWrite.All"];
  function paths(verb: string, suffix = "") {
    return new Set(roots.map(root => verb + " " + root + "/onenote/pages/{}" + suffix));
  }
  return {
    sources: [row], models: new Map([[id, { parent: model, response: method === "PUT" ? model : undefined }]]),
    resourcePages: new Map([["beta:resources/onenotepage.md", table]]),
    pageScopes: new Map([
      ["beta:api/page-get.md", ["Notes.Read", "Notes.Read.All", ...write]], ["beta:api/page-update.md", write],
      ["beta:api/page-delete.md", write], ["beta:api/page-copytosection.md", ["Notes.Create", ...write]],
    ]),
    apiRequests: new Map([
      ["beta:api/page-get.md", paths("GET")], ["beta:api/page-update.md", paths("PATCH", "/content")],
      ["beta:api/page-delete.md", paths("DELETE")], ["beta:api/page-copytosection.md", paths("POST", "/copyToSection")],
    ]),
  };
}

for (const method of ["PUT", "DELETE"]) {
  test("OneNote " + method + " stream conflict requires the complete page method table and supported targets", () => {
    const input = example(method);
    const [row] = input.sources;
    assert(row);
    const [decision] = eligibility(input);
    assert(decision?.kind === "excluded" && decision.evidence?.includes("beta:api/page-update.md") &&
      decision.evidence.includes("beta:api/page-delete.md"));
    for (const other of [{ method: "PATCH" }, { method: "DELETE", path: target.slice(0, -8) },
      { path: target + "Stream" }, { scopes: ["Notes.ReadWrite"] }, { documentation: ["new-api"] }]) {
      assert.equal(eligibility({ ...input, sources: [{ ...row, ...other }] })[0]?.kind, "pending");
    }
    assert.throws(() => eligibility({ ...input, models: new Map() }), /stream model/);
    assert.throws(() => eligibility({ ...input, apiRequests: new Map() }), /method targets/);
    for (const changed of [table.replace("page-get.md", "page-list.md"), table + "\n|[Put](../api/page-put.md)|None|Overwrite|"]) {
      assert.throws(() => eligibility({ ...input, resourcePages: new Map([["beta:resources/onenotepage.md", changed]]) }),
        /changed OneNote page methods/);
    }
    input.apiRequests.set("beta:api/new.md", new Set([method + " /me/onenote/pages/{}/content"]));
    assert.equal(eligibility(input)[0]?.kind, "pending");
  });
}

test("stream exclusions require every published page update and deletion to remain independently accounted for", () => {
  const generated = { sourceId: "beta:me.onenote.UpdatePagesContent", kind: "excluded" };
  const counterparts = ["v1.0", "beta"].flatMap(version => roots.flatMap(root => [
    { sourceId: version + ":api/page-update.md#PATCH " + root + "/onenote/pages/{}/content", kind: "pending" },
    { sourceId: version + ":" + root.split("/")[1] + ".onenote.DeletePages", kind: "pending" },
  ]));
  assertEligibleCounterparts([generated, ...counterparts]);
  for (const item of counterparts) {
    const others = [generated, ...counterparts.filter(x => x !== item)];
    assert.throws(() => assertEligibleCounterparts(others), /missing supported/);
    assert.throws(() => assertEligibleCounterparts([...others, { ...item, kind: "excluded" }]), /missing supported/);
    assert.throws(() => assertEligibleCounterparts([...others, { ...item, kind: "selected" }]), /missing supported/);
    assertEligibleCounterparts([...others, { ...item, kind: "omission", transportId: "on-page" }]);
  }
});

test("the update reference requires a command array and forbids a JSON page response", () => {
  const api = "In the request body, supply an array of [patchContentCommand](../resources/patchcontentcommand.md) objects.\n" +
    "If successful, this method returns a `204 No Content` response code.  No JSON data is returned for a PATCH request.";
  assertNoteUpdate(new Map([["page-update", api]]));
  for (const phrase of ["array", "204 No Content", "No JSON data", "PATCH"]) {
    assert.throws(() => assertNoteUpdate(new Map([["page-update", api.replace(phrase, "other")]])));
  }
});

test("only the exact generated page PATCH with incompatible entity request and response is excluded", () => {
  const nested = "/groups/{group-id}/sites/{site-id}/onenote/notebooks/{notebook-id}/sectionGroups/{sectionGroup-id}" +
    "/sections/{onenoteSection-id}/pages/{onenotePage-id}";
  const operationId = "groups.sites.onenote.notebooks.sectionGroups.sections.UpdatePages";
  const id = "beta:" + operationId;
  const item = example("PUT");
  const row = { ...item.sources[0]!, selector: "groups", path: nested, method: "PATCH", operationId, id,
    parameters: ["group-id", "site-id", "notebook-id", "sectionGroup-id", "onenoteSection-id", "onenotePage-id"] };
  const shape = { parent: "microsoft.graph.onenoteSection", target: model, request: model, response: model };
  const input: Evidence = { ...item, sources: [row], models: new Map([[id, shape]]),
    groupSchemas: new Map([[id, "ff6fc6db7602941614c0071140c7584f87b1f85200f625d0fca01a5402d2663a"]]) };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  for (const field of Object.keys(shape)) assert.throws(() => eligibility({ ...input,
    models: new Map([[id, { ...shape, [field]: "microsoft.graph.other" }]]) }), /entity update model/);
  assert.throws(() => eligibility({ ...input, groupSchemas: new Map([[id, "changed"]]) }), /body and response/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, parameters: row.parameters.slice(1) }] }), /selectors/);
  for (const change of [{ path: nested + "/content" }, { method: "POST", path: nested + "/onenotePatchContent" },
    { documentation: ["new"] }, { scopes: ["Notes.ReadWrite"] }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...row, ...change }] })[0]?.kind, "pending");
  }
  item.apiRequests.set("beta:api/new.md", new Set(["PATCH " + nested]));
  assert.equal(eligibility(input)[0]?.kind, "pending");
});

test("resource PUT must return the forbidden JSON representation, and the content GET must survive", () => {
  const operationId = "me.onenote.UpdateResourcesContent";
  const id = "v1.0:" + operationId;
  const row = { ...example("PUT").sources[0]!, id, version: "v1.0", operationId, parameters: ["onenoteResource-id"],
    path: "/me/onenote/resources/{onenoteResource-id}/content" };
  const type = "microsoft.graph.onenoteResource";
  const facts = "getting a JSON representation of a resource object or a resource collection is not supported.\n" +
    "## Methods\n| Method | Return type | Description |\n|:--|:--|:--|\n|[Get resource](../api/resource-get.md) | Stream | Read bytes.|";
  const key = "v1.0:api/resource-get.md";
  const input: Evidence = { sources: [row], models: new Map([[id, { parent: type, response: type }]]),
    resourcePages: new Map([["v1.0:resources/resource.md", facts]]),
    pageScopes: new Map([[key, ["Notes.Read", "Notes.Read.All", "Notes.ReadWrite", "Notes.ReadWrite.All"]]]),
    apiRequests: new Map([[key, new Set(roots.map(root => "GET " + root + "/onenote/resources/{}/content"))]]),
    groupSchemas: new Map([[id, "0ef88cf7ec1260b5502e191e9454eb08a293951d91e9e80ee519ca7cba380fa6"]]) };
  const decision = eligibility(input)[0]!;
  assert.equal(decision.kind, "excluded");
  assert.throws(() => eligibility({ ...input, models: new Map([[id, { parent: type }]]) }), /replacement model/);
  assert.throws(() => eligibility({ ...input, resourcePages: new Map() }), /resource evidence/);
  assert.equal(eligibility({ ...input, sources: [{ ...row, method: "DELETE" }] })[0]?.kind, "pending");
  assert.throws(() => assertEligibleCounterparts([decision]), /missing user task/);
  assertEligibleCounterparts([decision, { sourceId: "v1.0:me.onenote.GetResourcesContent", kind: "pending" }]);
});
