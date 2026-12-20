import assert from "node:assert/strict";
import test from "node:test";
import { reference } from "./docs.ts";
import { documentationSource, type Source } from "./families.ts";
import { provenance } from "./provenance.ts";

test("Excel hints preserve selector, version, verb, nesting and argument boundaries", () => {
  const path = "/drives/{drive-id}/items/{item-id}/workbook/worksheets/{sheet-id}/range(address='{address}')";
  const operation: Source = {
    id: "v1.0:range", kind: "operation", version: "v1.0", operationId: "range", method: "GET", path,
    topic: "Excel", subgroup: "ranges", documentation: [], grouped: [], scopes: [],
    selector: "drives", unusual: true, parameters: [], body: false,
  };
  function page(request: string, slug = "sheet", version = "v1.0") {
    return documentationSource(version, slug, ["Files.ReadWrite"], { topic: "Excel", subgroup: "ranges", request });
  }
  const request = "GET /me/drive/items/{}/workbook/worksheets/{}/Range(<address>)";
  const first = page(request);
  const twin = { ...page(request, "another"), scopes: ["Files.Read"] };
  const alternate = page(request, "sheet", "beta");
  const [record, document] = provenance({
    operationEvidence: new Map([[operation.id, { url: "https://learn.microsoft.com/graph/api/example" }]]),
    sources: [operation, first, twin, alternate, page(request.replace("GET", "PATCH")),
      page(request.replace("worksheets/{}/", "")), page(request.replace("(<address>)", "()"))],
    pageScopes: new Map([["v1.0:api/sheet.md", ["Files.ReadWrite"]]]),
  });
  assert.deepEqual(record?.workbookCandidates, [first.id, twin.id]);
  assert.deepEqual(record?.references, []);
  assert.equal(record?.operationEvidence?.url, "https://learn.microsoft.com/graph/api/example");
  assert.deepEqual(document?.scopeConflicts, [twin.id]);
  assert.equal(record?.evidence, "generated-unlinked");
  assert.deepEqual(document?.twins, [twin.id]);
  assert.deepEqual(document?.alternates, [alternate.id]);
  assert.equal(document?.evidence, "scope-candidate");
});

test("only explicit negative work rows support a negative delegation finding", () => {
  const negative = "|Delegated (work or school account)|Not supported.|Not supported.|";
  const other = "|Application|Files.Read.All|";
  const mixed = negative + "\n|Delegated (work or school account)|Files.Read|";
  const include = new Map([["negative.md", negative]]);
  assert(reference("[!INCLUDE [permissions-table](../includes/permissions/negative.md)]", include).unsupported);
  assert.equal(reference(other, include).unsupported, false);
  assert.equal(reference(mixed, include).unsupported, false);
});
