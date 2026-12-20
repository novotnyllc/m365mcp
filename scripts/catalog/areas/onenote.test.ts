import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Source } from "../families.ts";
import { reads } from "../../../packages/graph/src/reads/onenote.ts";
import { trustedReads } from "../resolution.ts";
import { area, resolutions } from "./onenote.ts";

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

test("OneNote metadata proofs keep both role hierarchies separate and preserve the alternate section page", () => {
  const transports = trustedReads(reads);
  assert.equal(transports.length, 22);
  assert.equal(resolutions.length, 26);
  assert.equal(new Set(resolutions.map(proof => proof.sourceId)).size, resolutions.length);
  for (const transport of transports) {
    const { id, path, operationId, documentation } = transport;
    assert.equal(transport.version, "v1.0");
    assert.equal(transport.method, "GET");
    if (id.startsWith("onenote.shared")) {
      assert.equal(transport.scope, "Notes.Read.All");
      const primary = resolutions.find(row => row.sourceId === "v1.0:" + operationId);
      assert.ok(primary?.kind === "selected");
      assert.equal(primary.siblings?.length, 1);
      const sibling = primary.siblings?.[0];
      assert.equal(sibling?.transportId, id);
      assert.equal(sibling?.preconditions, transport.preconditions);
      assert.equal(transport.projection, primary.projection);
      continue;
    }
    assert.equal(transport.scope, "Notes.Read");
    assert.match(path, /^\/me\/onenote\//);
    if (id === "onenote.text") {
      assert.equal(path, "/me/onenote/pages/{onenotePage-id}/content");
      assert.equal(JSON.parse(transport.preconditions).binary, "noteText");
      assert.deepEqual(JSON.parse(transport.projection), { text: "string" });
      const proof = resolutions.find(row => row.sourceId === "v1.0:me.onenote.GetPagesContent");
      assert.ok(proof?.kind === "selected" && proof.transportId === id && proof.documentation === "page-get");
      continue;
    }
    assert.doesNotMatch(path, /\/(?:content|resources)|^\/me\/onenote\/(?:sectionGroups|sections|pages)$/);
    const family = decide(operation("GET", path));
    assert.equal(family.effect, "read");
    assert.equal(family.status, undefined);
    for (const version of ["v1.0", "beta"]) {
      const proof = resolutions.find(row => row.sourceId === version + ":" + operationId);
      assert.ok(proof && proof.kind !== "excluded");
      assert.equal(proof.transportId, id);
      assert.equal(proof.version, version);
      assert.equal(proof.kind, version === "beta" ? "alternate" : "selected");
      assert.equal(proof.documentation, version === "beta" && id === "onenote.section" ? "section-get" : documentation);
      for (const key of ["target", "method", "path", "scope", "authority", "projection", "paging", "effect", "preconditions"] as const) {
        assert.equal(proof[key], transport[key]);
      }
    }
  }
});

test("OneNote creation and append retain separate proofs, scopes and owner preflights", () => {
  for (const [id, kind, scope, source, lookup] of [
    ["onenote.createPage", "selected", "Notes.Create", "v1.0:me.onenote.sections.CreatePages", "v1.0:me.onenote.GetSections"],
    ["onenote.appendPage", "omission", "Notes.ReadWrite", "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content", "v1.0:me.onenote.GetPages"],
  ] as const) {
    const proof = resolutions.find(candidate => candidate.sourceId === source);
    assert.ok(proof && proof.kind === kind);
    assert.equal(proof.transportId, id);
    assert.equal(proof.scope, scope);
    assert.equal(proof.preflights?.length, 1);
    const get = proof.preflights[0];
    assert.ok(get && get.sourceId === lookup && get.scope === scope);
    assert.equal(JSON.parse(get.preconditions).userRole, "Owner");
    assert.doesNotMatch(proof.preconditions, /onenote\.shared/);
  }
});

test("Only notebook creation uses the personal root without an existing notebook reference", () => {
  for (const [id, source, doc] of [
    ["onenote.createNotebook", "v1.0:me.onenote.CreateNotebooks", "onenote-post-notebooks"],
    ["onenote.createSection", "v1.0:me.onenote.notebooks.CreateSections", "notebook-post-sections"],
    ["onenote.createSectionGroup", "v1.0:me.onenote.notebooks.CreateSectionGroups", "notebook-post-sectiongroups"],
  ] as const) {
    const proof = resolutions.find(row => row.sourceId === source);
    assert.ok(proof?.kind === "selected");
    assert.equal(proof.transportId, id);
    assert.equal(proof.documentation, doc);
    assert.equal(proof.method, "POST");
    assert.equal(proof.scope, "Notes.Create");
    assert.equal(proof.familyEffect, "create");
    const conditions = JSON.parse(proof.preconditions);
    assert.deepEqual(conditions.fields, ["displayName"]);
    if (id === "onenote.createNotebook") {
      assert.equal(proof.path, "/me/onenote/notebooks");
      assert.equal(conditions.guard, "create");
      assert.deepEqual(conditions.consumes, {});
      assert.deepEqual(proof.preflights, []);
    } else {
      assert.equal(conditions.guard, "reread");
      assert.deepEqual(conditions.consumes, { notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] } });
      assert.equal(proof.preflights?.length, 1);
      const get = proof.preflights[0];
      assert.ok(get && get.sourceId === "v1.0:me.onenote.GetNotebooks" && get.scope === "Notes.Create");
      assert.equal(JSON.parse(get.preconditions).userRole, "Owner");
    }
  }
});
