import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import type { Source } from "./families.ts";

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
