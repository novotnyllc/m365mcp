import assert from "node:assert/strict";
import test from "node:test";
import { reads } from "../../packages/graph/src/reads/onenote.ts";
import { notebookPair } from "./resolution-notebooks.ts";

function pair(id: string, sibling: string, preconditions: object) {
  const t = reads.find(r => r.transport.id === id)?.transport;
  assert(t);
  const primary = { ...t, kind: "selected" as const, transportId: id, reason: "Owned.", sourceId: "v1.0:" + t.operationId };
  const second = { ...primary, transportId: sibling, authority: sibling, scope: "Notes.Read.All",
    preconditions: JSON.stringify(preconditions), reason: "Shared with the signed-in user." };
  return { primary, second };
}

test("shared notebook sibling requires the role guard, delegated scope and a separate producer", () => {
  const shared = { produces: { kind: "onenote.sharedNotebook", field: "id" }, sharedNotebook: true, pagingKey: "$skip" };
  const { primary, second } = pair("onenote.notebooks", "onenote.sharedNotebooks", shared);
  notebookPair(primary, second);
  for (const change of [{ scope: primary.scope }, { authority: primary.authority }, { preconditions: primary.preconditions },
    { preconditions: JSON.stringify({ ...shared, ownNotebook: true }) }, { paging: "single" }]) {
    assert.throws(() => notebookPair(primary, { ...second, ...change }));
  }
});

test("a shared notebook descendant cannot consume an owner reference", () => {
  const shared = { args: { pageId: "id" }, ids: { "onenotePage-id": "pageId" },
    consumes: { pageId: { kind: "onenote.sharedPage", from: ["onenote.sharedPages"], global: true } } };
  const { primary, second } = pair("onenote.page", "onenote.sharedPage", shared);
  notebookPair(primary, second);
  shared.consumes.pageId.from = ["onenote.pages"];
  assert.throws(() => notebookPair(primary, { ...second, preconditions: JSON.stringify(shared) }), /producer/);
});
