import assert from "node:assert/strict";
import test from "node:test";
import { calendarMemberLookup, pendingSharedCalendarReads, sharedCalendarReads } from "../../packages/graph/src/reads/calendar-shared.ts";
import { memberLookup, sharedPeopleReads } from "../../packages/graph/src/reads/people-shared.ts";
import type { Source } from "./families.ts";
import { peerEvidence } from "./resolution-peer.ts";
import { directory } from "./resolution-shared-mail.ts";
import type { Transport } from "./resolution.ts";

const all = [calendarMemberLookup, memberLookup, ...sharedCalendarReads, ...pendingSharedCalendarReads, ...sharedPeopleReads].map(c => c.transport);
const registry = new Map(all.map(t => [t.id, t]));
const member = "v1.0:users.user.GetUser";
const folder = registry.get("people.shared.folder")!.operationId;
const calendar = "v1.0:users.GetCalendar";
const pages = new Map([["v1.0:api/user-get.md", ["User.Read.All"]], [folder, ["Contacts.Read.Shared"]],
  ["v1.0:api/calendar-get.md#" + calendar, ["Calendars.Read.Shared"]]]);
function verify(t: Transport, scopes = pages, available = registry) {
  const source = { id: t.path === "/users" ? directory : t.operationId } as Source;
  return peerEvidence(t, source, available, id => ({ group: { status: "review", effect: "read" },
    source: { id, version: "v1.0", topic: "Cross-workload review", subgroup: "directory", operationId: "users.user.GetUser",
      selector: "users", grouped: [], body: false, unusual: false, parameters: [], kind: "operation", method: "GET", path: "/users/{user-id}", documentation: ["user-get"],
      scopes: [id === member ? "User.Read.All" : id === folder ? "Contacts.Read.Shared" : "Calendars.Read.Shared"] } as Source }), scopes);
}
test("delegation preserves the active member and independently authorized parent checks", () => {
  for (const t of all) {
    const ids = verify(t);
    const p = JSON.parse(t.preconditions);
    if (p.sharedMember) assert.equal(ids, undefined);
    else {
      assert.equal(ids?.[0], member);
      assert.throws(() => verify(t, new Map()));
      assert.throws(() => verify(t, pages, new Map()));
    }
    for (const change of [{ sharedHelpers: [] }, { consumes: {} }, { args: { userId: "id" } }]) {
      assert.throws(() => verify({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
    }
    assert.throws(() => verify({ ...t, authority: "mail.shared.lookup" }));
  }
  for (const [id, parent] of [["calendar.shared.event", calendar], ["people.shared.contact", folder]] as const) {
    const t = registry.get(id)!;
    assert.deepEqual(verify(t), [member, parent]);
    assert.throws(() => verify(t, new Map([["v1.0:api/user-get.md", ["User.Read.All"]]])));
  }
});

test("shared calendar windows retain the issuer, sensitivity and occurrence constraints", () => {
  for (const { transport } of pendingSharedCalendarReads) {
    assert.deepEqual(verify(transport), [member, calendar]);
    const p = JSON.parse(transport.preconditions);
    for (const patch of [{ sharedSelect: [] }, { calendarWindowDays: 32 }, { produces: { kind: "calendar.sharedEvent" } }]) {
      assert.throws(() => verify({ ...transport, preconditions: JSON.stringify({ ...p, ...patch }) }));
    }
    assert.throws(() => verify({ ...transport, id: "other", preconditions: "{}" }));
  }
  const incomplete = new Map(registry);
  incomplete.delete("calendar.shared.events");
  assert.throws(() => verify(registry.get("calendar.shared.instances")!, pages, incomplete), /series issuer/);
});

test("the shared availability permission never admits a peer selector or an alternate request body", async () => {
  const { availabilityReads } = await import("../../packages/graph/src/reads/calendar-availability.ts");
  for (const { transport: t } of availabilityReads) {
    const source = { id: t.version + ":" + t.operationId } as Source;
    const check = (candidate: Transport) => peerEvidence(candidate, source, registry, () => undefined, pages);
    assert.equal(check(t), undefined);
    const p = JSON.parse(t.preconditions);
    for (const change of [{ args: { ...p.args, userId: "id" } }, { ownAvailability: false }, { body: {} },
      { sharedResource: "calendar" }, { consumes: { userId: { kind: "calendar.sharedPeer", from: ["calendar.shared.lookup"] } } }]) {
      assert.throws(() => check({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
    }
    assert.throws(() => check({ ...t, path: "/users/{user-id}/calendar/events" }));
    assert.throws(() => check({ ...t, scope: "Calendars.ReadWrite.Shared" }));
  }
});
