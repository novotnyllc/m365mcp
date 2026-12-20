import assert from "node:assert/strict";
import test from "node:test";
import { chatSelfEvidence, selfEvidence, workPlans } from "./provenance-self.ts";
import type { Source } from "./families.ts";

test("signed-in work setting aliases require explicit user limits, exact templates and schema parity", () => {
  const sources: Source[] = workPlans.flatMap(row => [true, false].map((own): Source => ({
    kind: "operation", topic: "Calendar", subgroup: "mailbox", version: "v1.0", method: "GET",
    path: own ? row.path : row.alias, operationId: own ? row.own : row.user, id: "v1.0:" + (own ? row.own : row.user),
    documentation: [row.slug], scopes: [row.scope], parameters: own ? [] : ["user-id"], body: false,
    selector: own ? "me" : "users", grouped: [], unusual: false,
  })));
  const evidence = { sources, pageScopes: new Map(workPlans.map(row => ["v1.0:api/" + row.slug + ".md", [row.scope]])),
    groupSchemas: new Map(sources.map(s => [s.id, "same"])) };
  function page(slug: string) {
    const row = workPlans.find(r => r.slug === slug);
    assert(row);
    return ["When using delegated permissions with the `/users/{id}` endpoint, the ID must be the signed-in user's ID.",
      "GET " + row.path, "GET " + row.alias.replace("{user-id}", "{id | userPrincipalName}")].join("\n");
  }
  assert.equal(selfEvidence("v1.0", page, evidence).length, 3);
  assert.throws(() => selfEvidence("beta", page, evidence));
  for (const wording of ["signed-in", "GET /users/", "GET /me/"]) {
    assert.throws(() => selfEvidence("v1.0", slug => page(slug).replace(wording, ""), evidence));
  }
  evidence.groupSchemas.set(sources[0]!.id, "different");
  assert.throws(() => selfEvidence("v1.0", page, evidence));
});

test("delegated chat aliases cannot borrow application selectors or mismatched schemas", () => {
  const page = [
    "To get the chats of the specified user (who is the signed-in user) in the organization using delegated permission:",
    '<!-- { "blockType": "ignored" } -->', "```http", "GET /me/chats", "GET /users/{user-id | user-principal-name}/chats", "```", "",
    "To get the chats of the specified user (who may not be signed in or is different from the signed-in user) in the organization, using application permission:",
  ].join("\n");
  for (const version of ["v1.0", "beta"]) {
    const sources: Source[] = ["me", "users"].map(selector => ({
      kind: "operation", topic: "Teams", subgroup: "chats", method: "GET", selector, version,
      operationId: selector + ".ListChats", id: version + ":" + selector + ".ListChats",
      path: selector === "me" ? "/me/chats" : "/users/{user-id}/chats", grouped: [], body: false, unusual: false,
      parameters: selector === "me" ? ["$top"] : ["user-id", "$top"], documentation: ["chat-list"], scopes: ["Chat.ReadBasic"],
    }));
    const evidence = { sources, pageScopes: new Map([[version + ":api/chat-list.md", ["Chat.ReadBasic"]]]),
      groupSchemas: new Map(sources.map(s => [s.id, "shared"])) };
    assert.equal(chatSelfEvidence(version, page, evidence).sourceId, version + ":users.ListChats");
    for (const invalid of ["who is the signed-in user", "delegated permission", "application permission", "GET /me/chats"]) {
      assert.throws(() => chatSelfEvidence(version, page.replace(invalid, ""), evidence));
    }
    assert.throws(() => chatSelfEvidence(version, page, { ...evidence, pageScopes: new Map() }));
    assert.throws(() => chatSelfEvidence(version, page, { ...evidence, sources: sources.map(s => ({ ...s, parameters: [] })) }));
    evidence.groupSchemas.set(version + ":me.ListChats", "changed");
    assert.throws(() => chatSelfEvidence(version, page, evidence));
  }
});
