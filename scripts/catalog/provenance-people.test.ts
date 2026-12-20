import assert from "node:assert/strict";
import test from "node:test";
import type { Evidence } from "./families.ts";
import { oneChildEvidence } from "./provenance-people.ts";

function fixture() {
  const evidence: Evidence = { sources: [], pageScopes: new Map(), models: new Map(), groupSchemas: new Map() };
  const depth = "example below shows one level of nesting, but a contact can be located in a child of a child and so on.";
  const docs = new Map<string, string>();
  for (const single of [false, true]) {
    const slug = single ? "contact-get" : "user-list-contacts";
    const tail = "/contacts" + (single ? "/{id}" : "");
    const folder = "/contactFolders/{id}/childFolders/{id}";
    docs.set(slug, depth + "\nGET /me" + folder + "/..." + tail +
      "\nGET /users/{id | userPrincipalName}" + folder + tail);
    evidence.pageScopes.set("v1.0:api/" + slug + ".md", ["Contacts.Read"]);
    for (const user of [false, true]) {
      const selector = user ? "users" : "me";
      const operationId = selector + ".contactFolders.childFolders." + (single ? "GetContacts" : "ListContacts");
      const id = "v1.0:" + operationId;
      const path = (user ? "/users/{user-id}" : "/me") +
        "/contactFolders/{contactFolder-id}/childFolders/{contactFolder-id1}/contacts" + (single ? "/{contact-id}" : "");
      evidence.sources.push({ kind: "operation", version: "v1.0", method: "GET", path, selector, id, operationId,
        scopes: user ? ["Contacts.Read"] : [], documentation: user ? [slug] : [], grouped: [], unusual: false, body: false,
        topic: "People", subgroup: "contactFolders/contacts", parameters: [...(user ? ["user-id"] : []), "contactFolder-id",
          "contactFolder-id1", ...(single ? ["contact-id"] : ["#/components/parameters/top"]), "$select"] });
      evidence.groupSchemas?.set(id, single ? "single" : "collection");
      evidence.models?.set(id, { [single ? "response" : "collection"]: "microsoft.graph.contact" });
    }
  }
  return { evidence, docs, check: () => oneChildEvidence("v1.0", slug => docs.get(slug)!, evidence) };
}

test("one-child proof requires the literal example, matching model, path, parameter set and delegated scope", () => {
  const { evidence, check } = fixture();
  const pairs = check();
  assert.equal(pairs.length, 2);
  for (const item of pairs) {
    assert.equal(item.depth, 1);
    assert.equal(item.source.selector, "me");
    assert(!item.source.path.includes("..."));
    assert.deepEqual(item.scopes, ["Contacts.Read"]);
  }
  assert.equal(evidence.sources[0]?.scopes.length, 0);
  for (const pair of pairs) {
    for (const edit of ["scope", "matching", "depth", "selector", "model", "shape", "method", "parameters"]) {
      const copy = fixture();
      const { docs, evidence } = copy;
      const slug = pair.source.documentation[0]!;
      const key = evidence.sources.findIndex(row => row.id === pair.source.id);
      const row = evidence.sources[key];
      assert(row?.kind === "operation");
      if (edit === "scope") evidence.pageScopes.clear();
      if (edit === "matching") docs.set(slug, docs.get(slug)!.replace(".../", ""));
      if (edit === "depth") docs.set("contact-get", docs.get("contact-get")!.replace("one level", "three levels"));
      if (edit === "selector") evidence.sources[key] = { ...row, path: row.path.replace("/me/", "/users/") };
      if (edit === "model") evidence.models?.set(row.id, { response: "microsoft.graph.user" });
      if (edit === "shape") evidence.groupSchemas?.set(pair.related, "other");
      if (edit === "method") evidence.sources[key] = { ...row, method: "POST" };
      if (edit === "parameters") evidence.sources[key] = { ...row, parameters: [...row.parameters, "extra"] };
      assert.throws(copy.check);
    }
  }
});
