import assert from "node:assert/strict";
import type { Resolution, SiblingProof } from "./resolution.ts";

// Each shared reader has its own authority and reference namespace. A
// descendant is reachable only through lists rooted at a shared notebook.
export const notebooks = new Map([
  ["v1.0:me.onenote.ListNotebooks", "notebooks"],
  ["v1.0:me.onenote.GetNotebooks", "notebook"],
  ["v1.0:me.onenote.notebooks.ListSectionGroups", "notebookGroups"],
  ["v1.0:me.onenote.sectionGroups.ListSectionGroups", "childGroups"],
  ["v1.0:me.onenote.GetSectionGroups", "group"],
  ["v1.0:me.onenote.notebooks.ListSections", "notebookSections"],
  ["v1.0:me.onenote.sectionGroups.ListSections", "groupSections"],
  ["v1.0:me.onenote.GetSections", "section"],
  ["v1.0:me.onenote.sections.ListPages", "pages"],
  ["v1.0:me.onenote.GetPages", "page"],
  ["v1.0:me.onenote.GetPagesContent", "text"],
  ["v1.0:me.onenote.GetResourcesContent", "resource"],
]);

function shared(name: string) {
  const suffix = name.slice("onenote.".length);
  assert(name.startsWith("onenote.") && suffix, "invalid notebook reference");
  return "onenote.shared" + suffix.charAt(0).toUpperCase() + suffix.slice(1);
}

export function notebookPair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  const name = notebooks.get(first.sourceId);
  assert(name && first.kind === "selected" && first.transportId === "onenote." + name &&
    second.transportId === shared(first.transportId) && first.scope === "Notes.Read" && second.scope === "Notes.Read.All" &&
    first.documentation === second.documentation && first.projection === second.projection && first.paging === second.paging &&
    first.method === "GET" && first.effect === "read" && first.authority === first.transportId &&
    second.authority === second.transportId, "unreviewed shared notebook access");
  const expected = JSON.parse(first.preconditions);
  if (name === "notebooks" || name === "notebook") {
    assert(expected.ownNotebook === true && expected.sharedNotebook === undefined, "missing notebook owner guard");
    delete expected.ownNotebook;
    expected.sharedNotebook = true;
  }
  if (name !== "notebooks") {
    assert(expected.consumes && Object.keys(expected.consumes).length === (name === "resource" ? 3 : 1),
      "missing protected notebook parent");
    if (name === "resource") {
      assert(expected.binary === "noteResource" && expected.binaryHelpers?.length === 2);
      for (const helper of expected.binaryHelpers) {
        assert(helper.authority === first.authority && helper.scope === first.scope);
        helper.authority = second.authority;
        helper.scope = second.scope;
      }
    }
    for (const ref of Object.values<{ kind: string; from: string[] }>(expected.consumes)) {
      ref.kind = shared(ref.kind);
      ref.from = ref.from.map(shared);
    }
  }
  if (expected.produces) expected.produces.kind = shared(expected.produces.kind);
  assert.deepEqual(JSON.parse(second.preconditions), expected, "shared notebook producer or guard mismatch");
}
