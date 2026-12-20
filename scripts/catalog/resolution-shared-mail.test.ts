import assert from "node:assert/strict";
import test from "node:test";
import { documentationSource, type Source } from "./families.ts";
import { resolutions } from "./areas/cross-workload-review.ts";
import { mailPreviewReads } from "../../packages/graph/src/reads/mail-shared.ts";
import { sharedResolutions } from "./areas/mail.ts";
import { delegatedMessage, directory, directoryPair, previewPair, sharedMailEvidence } from "./resolution-shared-mail.ts";
import type { Transport } from "./resolution.ts";

const issuer = "mail.shared.lookup";
const member = "v1.0:users.user.GetUser";
const user: Source = { kind: "operation", topic: "Cross-workload review", subgroup: "directory",
  id: member, version: "v1.0", operationId: "users.user.GetUser", path: "/users/{user-id}", method: "GET",
  selector: "users", documentation: ["user-get"], scopes: ["User.Read.All"], grouped: [], body: false, unusual: false, parameters: [] };
const lookup = { sharedMailboxMember: true, args: { email: "smtp" }, filter: { field: "mail", op: "eq", arg: "email" },
  produces: { field: "id", kind: "mail.sharedPeer" } };
const registered: Transport = { id: issuer, authority: issuer, version: "v1.0", method: "GET", path: "/users",
  operationId: "users.user.ListUser", documentation: "user-list", scope: "User.Read.All", effect: "read", target: "users",
  paging: "page", projection: JSON.stringify({ id: "guid", displayName: "string", mail: "string" }), preconditions: JSON.stringify(lookup) };

test("only an exact filtered directory lookup can issue a verified shared mailbox reference", () => {
  const source = { ...user, id: directory, operationId: registered.operationId, path: "/users", documentation: ["user-list"] };
  const verify = (t: Transport) => sharedMailEvidence(t, source, new Map(), () => undefined, new Map());
  verify(registered);
  assert.throws(() => verify({ ...registered, scope: "User.ReadBasic.All" }));
  for (const change of [{ filter: undefined }, { sharedMailboxMember: false }, { args: { email: "text" } }]) {
    assert.throws(() => verify({ ...registered, preconditions: JSON.stringify({ ...lookup, ...change }) }));
  }
});

test("a delegated Inbox requires a separate grant, a protected member and current user lookup", () => {
  const id = "mail.shared.inbox";
  const documentation = "outlook-share-messages-folders";
  const request = "GET /users/{}/mailfolders('Inbox')";
  const operationId = "v1.0:concepts/" + documentation + ".md#" + request;
  const source = { ...documentationSource("v1.0", documentation, ["Mail.Read.Shared"],
    { topic: "Mail", subgroup: "shared-inbox", request }), id: operationId };
  const p = { sharedMailbox: true, args: { userId: "guid" }, ids: { "user-id": "userId" },
    consumes: { userId: { kind: "mail.sharedPeer", from: [issuer] } }, produces: { field: "id", kind: "mail.sharedInbox" },
    sharedMailboxHelpers: [{ operationId: user.operationId, method: "GET", version: "v1.0", path: user.path, documentation: "user-get",
      scope: "User.Read.All", authority: issuer, consumer: operationId, body: null,
      select: ["id", "mail", "userType", "externalUserState", "creationType"] }] };
  const t = { ...registered, id, authority: id, operationId, documentation, paging: "single", scope: "Mail.Read.Shared",
    path: "/users/{user-id}/mailfolders('Inbox')", preconditions: JSON.stringify(p),
    projection: JSON.stringify({ id: "id", displayName: "string", totalItemCount: "number", unreadItemCount: "number" }) };
  const verify = (entry: Transport, scope = "User.Read.All") => sharedMailEvidence(entry, source, new Map([[issuer, registered]]),
    key => key === member ? { source: user, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/user-get.md", [scope]]]));
  assert.deepEqual(verify(t), [member]);
  assert.throws(() => verify(t, "User.ReadBasic.All"));
  assert.throws(() => verify({ ...t, scope: "Mail.Read" }));
  assert.throws(() => verify({ ...t, path: "/users/{user-id}/mailFolders/{folder-id}" }));
  for (const change of [{ sharedMailbox: false }, { sharedMailboxHelpers: [] }, { consumes: {} }]) {
    assert.throws(() => verify({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
});

test("the member-only lookup stays separate from the basic directory lookup and its alternate", () => {
  const first = resolutions.find(row => row.sourceId === directory);
  assert(first?.kind === "selected" && first.siblings);
  const second = first.siblings.find(row => row.transportId === issuer);
  assert(second);
  directoryPair(first, second);
  assert.throws(() => directoryPair({ ...first, scope: second.scope }, second));
  assert.throws(() => directoryPair({ ...first, preconditions: second.preconditions }, second));
  const alternate = resolutions.find(row => row.sourceId === "beta:users.user.ListUser");
  assert(alternate?.kind === "alternate" && !alternate.siblings && alternate.scope === "User.ReadBasic.All");
});

test("a separate sender and text preview is bound to the same protected delegated Inbox selection", () => {
  const primary = sharedResolutions.find(r => r.sourceId === delegatedMessage);
  assert.ok(primary?.kind === "omission" && primary.siblings?.length === 1);
  const preview = primary.siblings[0]!;
  previewPair(primary, preview);
  assert.throws(() => previewPair(primary, { ...preview, transportId: primary.transportId }));
  assert.throws(() => previewPair(primary, { ...preview, preconditions: "{}" }));
  const t = mailPreviewReads[0]!.transport;
  const source = { ...documentationSource("v1.0", t.documentation, ["Mail.Read.Shared"],
    { topic: "Mail", subgroup: "shared-inbox", request: "GET " + primary.path }), id: delegatedMessage };
  const verify = (entry: Transport) => sharedMailEvidence(entry, source, new Map([[issuer, registered]]),
    key => key === member ? { source: user, group: { status: "review", effect: "read" } } : undefined,
    new Map([["v1.0:api/user-get.md", ["User.Read.All"]]]));
  assert.deepEqual(verify(t), [member]);
  for (const patch of [{ projection: primary.projection }, { scope: "Mail.Read" }, { authority: primary.authority },
    { projection: JSON.stringify({ ...JSON.parse(t.projection), body: "string" }) }, { path: "/users/{user-id}/messages/{message-id}" }]) {
    assert.throws(() => verify({ ...t, ...patch }));
  }
});
