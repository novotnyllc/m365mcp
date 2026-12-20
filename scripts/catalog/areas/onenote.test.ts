import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Source } from "../families.ts";
import { area } from "./onenote.ts";

function operation(method: string, path: string, version = "v1.0"): Source {
  return {
    kind: "operation", id: version + ":" + method + " " + path, version, topic: "OneNote", subgroup: "onenote", method, path,
    operationId: "onenote.operation", documentation: [], scopes: [], body: method !== "GET", parameters: [], grouped: [],
    selector: "me", unusual: false,
  };
}

function reference(method: string, path: string | null, version = "v1.0"): Source {
  const request = method + " " + path;
  return {
    kind: "documentation", id: version + ":api/page.md#" + request, version, topic: "OneNote", subgroup: "onenote", method, path,
    request, documentation: "page", scopes: ["Notes.ReadWrite"],
  };
}

function decide(row: Source) {
  const family = classify(area, row);
  assert(family, "unclassified " + row.id);
  return family;
}

test("owner selectors stay separate targets", () => {
  const prefixes = [
    "/me", "/users/{user-id}", "/groups/{group-id}", "/sites/{site-id}", "/sites/{site-id}/getByPath(path='{path}')",
    "/groups/{group-id}/sites/{site-id}", "/groups/{group-id}/sites/{site-id}/getByPath(path='{path}')",
  ];
  const families = prefixes.map(prefix => decide(operation("GET", prefix + "/onenote/notebooks")));
  assert(families.every(family => family.task === "list notebooks" && family.effect === "read" && family.status === undefined));
  assert.equal(new Set(families.map(family => family.target)).size, prefixes.length);
});

test("container chains stay apart", () => {
  assert.deepEqual(decide(operation("GET", "/me/onenote/sections/{onenoteSection-id}/pages")),
    { task: "list pages", target: "own OneNote > section", effect: "read" });
  assert.deepEqual(decide(operation("GET",
    "/users/{user-id}/onenote/notebooks/{notebook-id}/sectionGroups/{sectionGroup-id}/sections/{onenoteSection-id}/pages")),
  { task: "list pages", target: "OneNote of user by ID > notebook > section group > section", effect: "read" });
});

test("documented writes and read-only actions carry their own effects", () => {
  const page = "/me/onenote/pages/{onenotePage-id}";
  const rows = [
    operation("POST", "/me/onenote/notebooks"), operation("POST", "/me/onenote/sections/{onenoteSection-id}/pages"),
    operation("DELETE", page), operation("POST", page + "/copyToSection"),
    operation("POST", "/me/onenote/notebooks/{notebook-id}/copyNotebook"),
    operation("POST", "/me/onenote/notebooks/getNotebookFromWebUrl"),
    operation("GET", "/me/onenote/notebooks/getRecentNotebooks(includePersonalNotebooks={includePersonalNotebooks})"),
  ];
  assert.deepEqual(rows.map(row => decide(row)).map(family => [family.effect, family.status]), [
    ["create", undefined], ["create", undefined], ["delete", undefined], ["copy", undefined], ["copy", undefined],
    ["read", undefined], ["read", undefined],
  ]);
});

test("undocumented writes, spelling gaps and reference-only requests go to review", () => {
  const flagged: readonly [Source, RegExp][] = [
    [operation("PATCH", "/me/onenote/notebooks/{notebook-id}"), /generated write/],
    [operation("DELETE", "/me/onenote/sections/{onenoteSection-id}"), /generated write/],
    [operation("PUT", "/me/onenote/pages/{onenotePage-id}/content"), /generated write/],
    [operation("POST", "/me/onenote/resources"), /generated write/],
    [operation("POST", "/me/onenote/sections"), /generated write/],
    [operation("GET", "/me/onenote/operations"), /generated read/],
    [operation("POST", "/me/onenote/pages/{onenotePage-id}/onenotePatchContent"), /no equivalence/],
    [reference("PATCH", "/me/onenote/pages/{id}/content"), /no OpenAPI template/],
    [reference("POST", "/me/onenote/notebooks/GetNotebookFromWebUrl"), /spells the action differently/],
    [reference("POST", "/me/onenote/sectionGroups/{id}/sectionGroups"), /no OpenAPI template/],
  ];
  for (const [row, reason] of flagged) {
    const family = decide(row);
    assert.equal(family.status, "review", row.id);
    assert.match(family.reason ?? "", reason, row.id);
  }
});

test("unknown owners, segments and methods stay unclassified", () => {
  const unknown = [
    operation("GET", "/me/onenote/unknown"), operation("GET", "/me/onenote/notebooks/{notebook-id}/pages"),
    operation("POST", "/me/onenote/pages/{onenotePage-id}/copyNotebook"), operation("GET", "/me/onenote/pages/{onenotePage-id}/copyToSection"),
    operation("GET", "/drives/{drive-id}/onenote/notebooks"), operation("GET", "/me/onenotex/notebooks"),
    operation("GET", "/me/onenote/notebooks/"), operation("GET", "/me/onenote/constructor"),
    operation("GET", "/me/onenote/pages/{onenotePage-id}/content/extra"), operation("PUT", "/me/onenote/notebooks"),
    operation("POST", "/me/onenote/notebooks/$count"), reference("GET", null),
  ];
  for (const row of unknown) assert.equal(classify(area, row), undefined, row.id);
  assert.throws(() => review(area, [operation("GET", "/me/onenote/unknown")]), /unclassified/);
  assert.equal(classify(area, { ...operation("GET", "/me/onenote/notebooks"), topic: "SharePoint" }), undefined);
});
