import assert from "node:assert/strict";
import test from "node:test";
import { actionProof } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const base = { version: "v1.0", method: "PATCH", target: "me", scope: "Notes.ReadWrite",
  authority: "onenote.appendPage", id: "onenote.appendPage", role: "change", paging: "single", effect: "write",
  path: "/me/onenote/pages/{onenotePage-id}/content", operationId: "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content",
  projection: "{}", documentation: "page-update" } as const;

test("page appends require owner ancestry, a fixed body target and a fresh expanded parent", () => {
  const ids = { "onenotePage-id": "pageId" };
  const consumes = { notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] },
    sectionId: { kind: "onenote.section", from: ["onenote.notebookSections"], parents: ["notebookId"] },
    pageId: { kind: "onenote.page", from: ["onenote.pages"], parents: ["sectionId"] } };
  const p = { ids, consumes, guard: "reread", notesAction: "appendPage", status: 204, encoding: "application/json",
    requiresRights: ["onenote.notebooks", "onenote.notebookSections", "onenote.pages"], fields: ["text"],
    fixed: { action: "append", target: "body" } };
  const t: ChangeTransport = { ...base, preconditions: JSON.stringify(p), preflights: [{
    ...base, id: base.id + ".preflight", role: "preflight", consumer: base.operationId, method: "GET", effect: "read",
    operationId: "me.onenote.GetPages", path: "/me/onenote/pages/{onenotePage-id}", documentation: "page-get",
    preconditions: JSON.stringify({ ids, consumes, userRole: "Owner", select: "id,title,lastModifiedDateTime",
      expand: "parentNotebook,parentSection" }),
    projection: JSON.stringify({ fields: ["id","title","lastModifiedDateTime"],
      parentNotebook: ["id","displayName","isShared","userRole"], parentSection: ["id","displayName"] }),
  }] };
  assert.equal(actionProof(t)?.sourceId, base.operationId);
  for (const change of [{ fixed: { action: "replace", target: "body" } }, { consumes: {} }, { fields: ["html"] }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, preflights: [] }), /lookup/);
  assert.throws(() => actionProof({ ...t, id: "sharepoint.items.rename" }), /page/);
  assert.throws(() => actionProof({ ...t, id: "sharepoint.items.rename", preconditions: "{}" }), /title/);
});
