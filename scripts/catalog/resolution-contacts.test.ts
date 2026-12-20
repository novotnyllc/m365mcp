import assert from "node:assert/strict";
import test from "node:test";
import type { ChangeTransport } from "./resolution.ts";
import { actionProof } from "./resolution-actions.ts";

test("contacts deletion requires the protected default contact, independent GET scope and an ETag", () => {
  const id = "people.contacts.delete";
  const ids = { "contact-id": "contactId" };
  const consumes = { contactId: { kind: "people.contact", from: ["people.contacts.list"] } };
  const p = { ids, consumes, fields: [], guard: "etag", status: 204,
    args: { required: ["contactId"], properties: { contactId: {} }, additionalProperties: false } };
  const base = { id, authority: id, version: "v1.0", target: "me", path: "/me/contacts/{contact-id}", paging: "single" } as const;
  const get = { ...base, id: id + ".preflight", role: "preflight", method: "GET", effect: "read", scope: "Contacts.Read",
    consumer: "me.DeleteContacts", operationId: "me.GetContacts", documentation: "contact-get",
    preconditions: JSON.stringify({ ids, consumes, args: { contactId: "id" } }),
    projection: JSON.stringify({ id: "id", displayName: "string" }) } as const;
  const t: ChangeTransport = { ...base, scope: "Contacts.ReadWrite", method: "DELETE", effect: "write", role: "change",
    operationId: get.consumer, documentation: "contact-delete", preconditions: JSON.stringify(p), preflights: [get], projection: "{}" };
  assert.equal(actionProof(t)?.checks[0]?.sourceId, "v1.0:me.GetContacts");
  for (const change of [{ guard: "reread" }, { consumes: {} }, { fields: ["displayName"] }, { fixed: {} }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, version: "beta" }));
  assert.throws(() => actionProof({ ...t, preflights: [] }));
  assert.throws(() => actionProof({ ...t, preflights: [{ ...get, scope: t.scope }] }));
});
