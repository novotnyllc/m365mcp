import assert from "node:assert/strict";
import test from "node:test";
import type { Source } from "./families.ts";
import { membershipEvidence } from "./resolution-membership.ts";
import type { Transport } from "./resolution.ts";

const source: Source = { id: "v1.0:me.ListMemberOf", operationId: "me.ListMemberOf", topic: "Cross-workload review",
  subgroup: "me/memberOf", selector: "me", kind: "operation", path: "/me/memberOf", version: "v1.0", method: "GET",
  documentation: ["user-list-memberof"], scopes: ["GroupMember.Read.All"], parameters: [], grouped: [], body: false, unusual: false };
const issuer = "mail.groups.memberships";
const registered: Transport = { id: issuer, authority: issuer, target: "me", effect: "read", operationId: source.operationId,
  version: "v1.0", method: "GET", scope: "GroupMember.Read.All", path: source.path, documentation: "user-list-memberof",
  paging: "page", projection: '{"id":"guid","displayName":"string"}',
  preconditions: '{"groupMail":true,"groupMailSelect":["groupTypes"],"produces":{"field":"id","kind":"mail.group"}}' };
const verify = (t: Transport, scopes = source.scopes) => membershipEvidence(t,
  { ...source, id: t.version + ":" + t.operationId }, new Map([[issuer, registered]]),
  () => ({ source, group: { effect: "read", status: "review" } }), new Map([["v1.0:api/user-list-memberof.md", scopes]]));
test("a direct group probe preserves the Planner scope and exact container binding", () => {
  assert.equal(verify(registered), undefined);
  assert.throws(() => verify(registered, ["User.Read"]));
  assert.throws(() => verify({ ...registered, path: "/me/transitiveMemberOf" }));
  const id = "tasks.planner.membershipPlans";
  const operationId = "groups.planner.ListPlans";
  const p = { groupMail: true, taskContainer: "basicGroup", args: { groupId: "guid" }, ids: { "group-id": "groupId" },
    consumes: { groupId: { kind: "mail.group", from: [issuer] } }, matchArgs: { "container.containerId": "groupId" },
    groupMailHelpers: [{ operationId: source.operationId, method: "GET", version: "v1.0", path: source.path,
      documentation: registered.documentation, scope: registered.scope, authority: issuer, body: null,
      select: ["id", "groupTypes"], top: 999, consumer: operationId }] };
  const t = { ...registered, id, authority: id, version: "beta", operationId, scope: "Tasks.Read", target: "groups",
    path: "/groups/{group-id}/planner/plans", documentation: "plannergroup-list-plans",
    projection: '{"title":"string","createdDateTime":{"nullable":"string"}}', preconditions: JSON.stringify(p) } as const;
  assert.deepEqual(verify(t), [source.id]);
  for (const change of [{ taskContainer: undefined }, { groupMailHelpers: [] }, { matchArgs: {} }, { consumes: {} }]) {
    assert.throws(() => verify({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
});

test("each direct group mail read pins its own consumer and protected group chain", async () => {
  const { groupMailReads, groupMembership } = await import("../../packages/graph/src/reads/mail-groups.ts");
  assert.equal(verify(groupMembership.transport), undefined);
  assert.equal(groupMailReads.length, 11);
  for (const { transport } of groupMailReads) {
    assert.deepEqual(verify(transport), [source.id]);
    const p = JSON.parse(transport.preconditions);
    p.groupMailHelpers[0].consumer = "groups.unrelated";
    assert.throws(() => verify({ ...transport, preconditions: JSON.stringify(p) }));
  }
});

test("direct group summaries and user names cannot become directory inventory", async () => {
  const { groupDirectoryReads } = await import("../../packages/graph/src/reads/mail-groups.ts");
  assert.equal(groupDirectoryReads.length, 3);
  for (const { transport } of groupDirectoryReads) {
    assert.deepEqual(verify(transport), [source.id]);
    assert.throws(() => verify({ ...transport, scope: "Directory.Read.All" }));
    assert.throws(() => verify({ ...transport, projection: '{"mail":"string"}' }));
    const p = JSON.parse(transport.preconditions);
    p.groupMailSelect = ["mail"];
    assert.throws(() => verify({ ...transport, preconditions: JSON.stringify(p) }));
  }
});

test("group calendars require independent rights, event sensitivity and bounded view evidence", async () => {
  const { groupCalendarReads } = await import("../../packages/graph/src/reads/calendar-group.ts");
  for (const { transport } of groupCalendarReads) {
    assert.deepEqual(verify(transport), [source.id]);
    assert.throws(() => verify({ ...transport, scope: "Calendars.ReadBasic" }));
    const p = JSON.parse(transport.preconditions);
    for (const patch of [{ groupMailHelpers: [] }, { groupMailSelect: ["attendees"] }, { calendarWindowDays: 180 },
      { consumes: { groupId: { kind: "mail.group", from: ["mail.groups.summary"] } } }]) {
      assert.throws(() => verify({ ...transport, preconditions: JSON.stringify({ ...p, ...patch }) }));
    }
  }
});
