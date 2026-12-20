import assert from "node:assert/strict";
import test from "node:test";
import { defineRead, type ReadSpec } from "../src/contracts.ts";
import { evidenceReads, extraReads } from "../src/registry.ts";
import { eventFields, eventRoleOps } from "../src/event-roles.ts";
import { eventReadContracts as reads } from "../src/reads/meetings.ts";

const organizer = reads.find(read => read.operation.op === "meetings.webinars.organizer");
assert.ok(organizer);
const spec = {
  op: "meetings.webinars.organizer", topic: "meetings.events", source: "Webinars and town halls", revision: "2",
  label: { en: "Mine", es: "Míos", ja: "自分" }, description: "Fixture.", terms: "webinar", example: {},
  scope: "VirtualEvent.Read", target: "solutions", effect: "read", version: "v1.0", method: "GET",
  path: "/solutions/virtualEvents/webinars/getByUserRole(role='organizer')",
  operationId: "solutions.virtualEvents.webinars.getByUserRole", documentation: "virtualeventwebinar-getbyuserrole",
  paging: "page", skipSelect: true, skipTop: true, fields: eventFields.webinars, produces: { field: "id", kind: "meetings.webinar" },
} as const satisfies ReadSpec;

test("only the four closed role lookups compile, each pinned to its documented role", () => {
  assert.deepEqual([...eventRoleOps.keys()].sort(), ["meetings.townhalls.coOrganizer", "meetings.townhalls.organizer",
    "meetings.webinars.coOrganizer", "meetings.webinars.organizer"]);
  const compiled = reads.filter(read => eventRoleOps.has(read.operation.op));
  assert.deepEqual(compiled.map(read => read.transport.path).sort(), [
    "/solutions/virtualEvents/townhalls/getByUserRole(role='coOrganizer')",
    "/solutions/virtualEvents/townhalls/getByUserRole(role='organizer')",
    "/solutions/virtualEvents/webinars/getByUserRole(role='coOrganizer')",
    "/solutions/virtualEvents/webinars/getByUserRole(role='organizer')",
  ]);
  for (const read of compiled) {
    assert.deepEqual(read.right.scopes, ["VirtualEvent.Read"]);
    assert.equal(read.operation.args.properties && Object.keys(read.operation.args.properties).length, 0);
    assert.equal(read.plan({}).url.href, "https://graph.microsoft.com/v1.0" + read.transport.path);
  }
  assert.ok(defineRead(spec));
});

test("role, path, key, scope, version, projection and producer variants are refused", () => {
  const variants: object[] = [
    { path: "/solutions/virtualEvents/webinars/getByUserRole(role='attendee')" },
    { path: "/solutions/virtualEvents/webinars/getByUserRole(role='{role}')" },
    { path: "/solutions/virtualEvents/webinars/getByUserRole(role=\"organizer\")" },
    { path: "/solutions/virtualEvents/townhalls/getByUserRole(role='organizer')" },
    { path: "/solutions/virtualEvents/webinars/getByUserRole(role='coOrganizer')" },
    { path: "/solutions/virtualEvents/webinars/getByUserRole(role='organizer')/sessions" },
    { op: "meetings.webinars.attendee" }, { op: "meetings.webinars.coOrganizer" },
    { version: "beta" }, { scope: "VirtualEvent.ReadWrite" }, { target: "me" },
    { operationId: "solutions.virtualEvents.webinars.getByUserIdAndRole" }, { documentation: "virtualeventwebinar-get" },
    { paging: "single" }, { skipSelect: undefined }, { skipTop: undefined }, { example: { role: "organizer" } },
    { args: { role: "text" } }, { filter: { field: "status", op: "eq", arg: "status" } },
    { fields: { ...eventFields.webinars, coOrganizers: ["string"] } }, { fields: eventFields.townhalls },
    { produces: { field: "id", kind: "meetings.townhall" } }, { produces: undefined },
  ];
  for (const change of variants) assert.throws(() => defineRead({ ...spec, ...change } as ReadSpec), JSON.stringify(change));
  assert.throws(() => defineRead({ ...spec, op: "meetings.webinars.byUserAndRole",
    path: "/solutions/virtualEvents/webinars/getByUserIdAndRole(userId='a',role='organizer')" } as ReadSpec));
  assert.throws(() => defineRead({ ...spec, op: "meetings.other.lookup", path: "/me/onlineMeetings/getAll(role='organizer')" } as ReadSpec));
});

test("event contracts have offline evidence without changing default read permissions", () => {
  for (const read of reads) {
    assert.ok(evidenceReads.includes(read));
    assert.ok(!extraReads.some(selected => selected.right.id === read.right.id));
  }
});
