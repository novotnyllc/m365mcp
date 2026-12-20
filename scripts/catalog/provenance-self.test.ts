import assert from "node:assert/strict";
import test from "node:test";
import { selfEvidence, workPlans } from "./provenance-self.ts";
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
