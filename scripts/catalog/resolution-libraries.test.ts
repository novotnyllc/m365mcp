import assert from "node:assert/strict";
import test from "node:test";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import type { Source } from "./families.ts";
import type { SiblingProof, Transport } from "./resolution.ts";
import { libraryPair, libraryRoot, librarySources } from "./resolution-libraries.ts";
import { membershipEvidence } from "./resolution-membership.ts";

test("library locations require independent group and site templates plus explicit team identity", () => {
  const team = "The group has the same ID as the team - for example, `/groups/{id}/team` is the same as `/teams/{id}`.";
  const list = "GET /groups/{groupId}/drives\nGET /sites/{siteId}/drives";
  const get = list.replaceAll("/drives", "/drive");
  librarySources(team, list, get);
  assert.throws(() => librarySources("", list, get));
  assert.throws(() => librarySources(team, list.split("\n")[0]!, get));
  assert.throws(() => librarySources(team, list, get.replace("/groups", "/teams")));
});

test("each root sibling seals its location and requires the matching parent and probes", () => {
  const primary = evidenceReads.find(r => r.transport.id === "files.drive.root.children.list")!.transport;
  const proof: SiblingProof = { ...primary, kind: "omission", transportId: primary.id, sourceId: libraryRoot,
    path: "/drives/{}/root/children", reason: "Root children" };
  for (const [location, key, from, producers] of [
    ["teams", "teamId", "teams.joined", ["files.teams.libraries"]],
    ["shared", "groupId", "mail.groups.memberships", ["files.shared.library"]],
    ["sharepoint", "siteId", "sharepoint.sites.get", ["files.sharepoint.libraries", "files.sharepoint.default"]],
  ] as const) {
    const site = location === "sharepoint";
    const id = "files." + location + ".root";
    const sibling = { ...proof, transportId: id, authority: id };
    libraryPair(proof, sibling);
    assert.throws(() => libraryPair(proof, { ...sibling, authority: primary.id }));
    assert.throws(() => libraryPair(proof, { ...sibling, sourceId: "beta:other" }));
    const registry = new Map<string, Transport>(evidenceReads.map(r => [r.transport.id, r.transport]));
    const issuer = registry.get(from)!;
    const { operationId, path, documentation, scope } = issuer;
    const parent = "v1.0:" + operationId;
    const kind = "files." + location + ".library";
    for (const op of producers) registry.set(op, { ...primary, id: op, preconditions: JSON.stringify({ produces: { kind } }) });
    const p = { library: location, librarySelect: ["sharepointIds", "deleted", "malware"],
      args: { [key]: site ? "siteId" : "guid", driveId: "driveId" }, ids: { "drive-id": "driveId" },
      consumes: { driveId: { kind, from: producers, parents: [key] },
        [key]: { kind: JSON.parse(issuer.preconditions).produces.kind, from: [from] } },
      localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
      ...(!site && { libraryHelpers: [{ operationId, path, scope, documentation, authority: from,
        method: "GET", version: "v1.0", body: null, consumer: libraryRoot,
        ...(location === "shared" && { select: ["id", "groupTypes"], top: 999 }) }] }) };
    const root = { ...primary, id, authority: id, projection: JSON.stringify({
      name: "string", size: "number", lastModifiedDateTime: { nullable: "string" },
    }) };
    const verify = (patch: object, grants = [scope]) => membershipEvidence(
      { ...root, preconditions: JSON.stringify({ ...p, ...patch }) }, { id: libraryRoot } as Source, registry,
      () => ({ group: { effect: "read", status: "review" }, source: { id: parent, kind: "operation", operationId, version: "v1.0", topic: "fixture", subgroup: "fixture",
        grouped: [], selector: issuer.target, unusual: false, body: false, parameters: [],
        method: "GET", path, documentation: [documentation], scopes: [scope] } as Source }),
      new Map([["v1.0:api/" + documentation + ".md", grants]]));
    assert.deepEqual(verify({}), site ? [] : [parent]);
    for (const patch of [{ libraryHelpers: [] }, { librarySelect: [] }, { consumes: {} }, { localItem: false },
      { consumes: { ...p.consumes, driveId: { ...p.consumes.driveId, parents: ["other"] } } },
      { matchArgs: {} }, { produces: { kind: "files.driveItem" } }]) assert.throws(() => verify(patch));
    assert.throws(() => verify({}, ["Files.Read"]));
    registry.delete(producers[0]);
    assert.throws(() => verify({}), /producer/);
  }
});
