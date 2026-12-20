import assert from "node:assert/strict";
import { test } from "node:test";
import { classify, type Source } from "../families.ts";
import { area, resolutions } from "./cross-workload-review.ts";

function family(method: string, path: string, documentation: string[] = []) {
  const source: Source = {
    id: path, topic: area.topic, version: "v1.0", subgroup: "fixture", scopes: [],
    kind: "operation", method, path, operationId: "test", documentation,
    selector: path.split("/")[1] ?? "", grouped: [], parameters: [], body: false, unusual: false,
  };
  return classify(area, source);
}

test("search is a read, separate from tenant answer edits and Copilot", () => {
  const search = family("POST", "/search/query", ["search-query"]);
  assert.equal(search?.effect, "read");
  assert.notEqual(search?.status, "excluded");
  assert.notEqual(search?.target, family("POST", "/copilot/search")?.target);
  assert.equal(family("POST", "/search/bookmarks", ["search-searchentity-post-bookmarks"])?.status, "excluded");
  assert.equal(family("GET", "/search/query"), undefined);
  assert.equal(family("POST", "/search/query/anything"), undefined);
});

test("membership, sharing and notification actions preserve the target and consequence", () => {
  assert.notEqual(family("GET", "/me/memberOf")?.target, family("GET", "/users/{id}/memberOf")?.target);
  assert.notEqual(family("GET", "/users")?.target, family("GET", "/users/{id}")?.target);
  assert.equal(family("POST", "/me/checkMemberGroups")?.effect, "read");
  assert.equal(family("POST", "/groups/{id}/members/$ref")?.effect, "add membership");
  assert.equal(family("DELETE", "/groups/{id}/members/{id}/$ref")?.effect, "remove membership");
  assert.equal(family("POST", "/groups/{id}/subscribeByMail")?.effect, "delivery preference");
  assert.equal(family("POST", "/me/notifications")?.effect, "notify");
  assert.equal(family("POST", "/me/communications/callSettings/delegates")?.effect, "share");
  assert.equal(family("DELETE", "/me/activities/{id}")?.effect, "destructive");
});

test("missing evidence leaves calls pending and unknown services or actions unmatched", () => {
  assert.notEqual(family("POST", "/communications/calls")?.status, "excluded");
  assert.equal(family("POST", "/communications/calls", ["application-post-calls"])?.status, "excluded");
  assert.equal(family("GET", "/communications/getAllOnlineMeetingMessages()")?.status, undefined);
  assert.equal(family("GET", "/unreviewed"), undefined);
  assert.equal(family("GET", "/me/newWorkload"), undefined);
  assert.equal(family("POST", "/me/activities/{id}/unreviewed"), undefined);
});

test("only the exact email lookup is selected on the users collection", () => {
  const lookup = resolutions.filter(row => row.sourceId.endsWith(":users.user.ListUser"));
  assert.equal(lookup.length, 2);
  for (const proof of lookup) {
    assert(proof.kind === "selected" || proof.kind === "alternate");
    assert.equal(proof.scope, "User.ReadBasic.All");
    assert.equal(proof.path, "/users");
    assert.equal(proof.authority, "people.directory.lookup");
    assert.deepEqual(JSON.parse(proof.projection), { displayName: { nullable: "string" }, mail: "string" });
    const policy = JSON.parse(proof.preconditions);
    assert.deepEqual(policy.args, { email: "smtp" });
    assert.deepEqual(policy.filter, { field: "mail", op: "eq", arg: "email" });
  }
});
