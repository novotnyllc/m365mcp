import assert from "node:assert/strict";
import test from "node:test";
import { eligibility } from "./eligibility.ts";
import { resolvePending } from "./resolution.ts";
import { documentationSource, type Source } from "./families.ts";

type Operation = Extract<Source, {kind: "operation"}>;
const fingerprint = "6e8852e0b42c04310daf52081862a298b2c2cb7f8ddf2300d74228dedb522fec";
function operation(path: string, operationId: string): Operation {
  return { kind: "operation", method: "GET", path, operationId, id: "beta:" + operationId, version: "beta",
    topic: "Teams", subgroup: "teams", scopes: [], documentation: [], body: false, parameters: [], grouped: [], selector: "me", unusual: false };
}
function fixture(path = "/me/joinedTeams", name = "me.ListJoinedTeams", count = "me.joinedTeams.GetCount") {
  const list = { ...operation(path, name), documentation: ["teams-list"] };
  const row = operation(path + "/$count", count);
  const target = "microsoft.graph.teamCollectionResponse";
  const scopes = ["Team.ReadBasic.All", "TeamSettings.Read.All", "TeamSettings.ReadWrite.All"];
  const page = "beta:api/teams-list.md";
  const input = {
    sources: [row], groupSchemas: new Map([[row.id, fingerprint]]),
    resourcePages: new Map([["beta:resources/team.md", "[List all teams in an organization](../api/teams-list.md)"]]),
    models: new Map([[list.id, { response: target, target, collection: "microsoft.graph.team" }], [row.id, { parent: target }]]),
    pageScopes: new Map([[page, scopes]]), apiRequests: new Map([[page, new Set(["GET " + path])]]),
  };
  return { row, list: { ...list, scopes }, input, page };
}

test("a selected sibling can identify the collection without authorizing its count", () => {
  const { row, list, input, page } = fixture();
  const selected = { sourceId: list.id, kind: "selected" as const, transportId: "teams.joined" };
  const pending = { sourceId: row.id, kind: "pending" as const };
  const decisions = resolvePending([selected, pending], { ...input, sources: [list, row] }, new Set());
  assert.deepEqual(decisions[0], selected);
  assert.equal(decisions[1]?.kind, "pending");
  assert.equal(decisions[1]?.transportId, undefined);
  assert.equal(decisions[1]?.evidence, list.id + ", " + page);
  assert.match(decisions[1]?.reason ?? "", /microsoft.graph.team collection.*delegated candidates/);
  input.pageScopes.set(page, []);
  const [denial] = eligibility({ ...input, unsupported: new Set([page]) }, [list, row]);
  assert.equal(denial?.kind, "pending");
  assert.match(denial?.reason ?? "", /list pages explicitly deny/);
});

test("count links require exact request selectors, schema, response fingerprint, topic and version", () => {
  const { row, list, input } = fixture();
  for (const changed of [{ method: "POST" }, { path: "/users/{id}/joinedTeams" }, { version: "v1.0" },
    { topic: "People" }, { path: "/me/joinedTeams/" }, { body: true }]) {
    assert.equal(eligibility(input, [{ ...list, ...changed }, row])[0]?.evidence, undefined);
  }
  assert.throws(() => eligibility(input, [list, list]), /ambiguous count sibling/);
  assert.equal(eligibility({ ...input, groupSchemas: new Map([[row.id, "0".repeat(64)]]) }, [list])[0]?.evidence, undefined);
  input.models.set(row.id, { parent: "microsoft.graph.chatCollectionResponse" });
  assert.equal(eligibility(input, [list])[0]?.evidence, undefined);
});

test("organization inventory requires its own exact method and identity, model and pinned list evidence", () => {
  const { row, list, input, page } = fixture("/teams", "teams.team.ListTeam", "teams.GetCount-ff25");
  const [result] = eligibility(input, [list, row]);
  assert.equal(result?.kind, "excluded");
  assert.match(result?.evidence ?? "", /beta:resources\/team.md/);
  for (const changed of [{ ...operation(row.path, "other") }, { method: "POST" }, { documentation: ["other"] },
    { scopes: ["Team.ReadBasic.All"] }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...row, ...changed }] }, [list])[0]?.kind, "pending");
  }
  assert.equal(eligibility(input)[0]?.kind, "pending");
  assert.throws(() => eligibility({ ...input, resourcePages: new Map() }, [list]), /resource evidence/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }, [list]), /permission evidence/);
  input.apiRequests.set(page, new Set(["GET /teams", "GET /teams/$count"]));
  assert.equal(eligibility(input, [list])[0]?.kind, "pending");
});

test("explicit count references stay distinct from list-only delegation and query options", () => {
  const doc = documentationSource("beta", "user-get-transitivereports", ["User.Read"], {
    topic: "People", subgroup: "reports", request: "GET /users/{}/transitiveReports/$count",
  });
  const key = "beta:api/user-get-transitivereports.md";
  const pages = new Map([[key, new Set(["GET /users/{}/transitiveReports/$count"])]]);
  const input = { sources: [doc], apiRequests: pages, pageScopes: new Map([[key, ["User.Read"]]]) };
  const [decision] = eligibility(input);
  assert.equal(decision?.kind, "pending");
  assert.match(decision?.reason ?? "", /count has a documented request/);
  pages.set(key, new Set(["GET /users/{}/transitiveReports"]));
  assert.doesNotMatch(eligibility(input)[0]?.reason ?? "", /count has a documented request/);
});
