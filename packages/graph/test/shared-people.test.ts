import assert from "node:assert/strict";
import test from "node:test";
import { peopleRoute, sharedPeople } from "../src/shared-people.ts";

function descriptor(op: Parameters<typeof peopleRoute>[0]) {
  return {
    ...peopleRoute(op), topic: op.startsWith("people.shared.") ? "people.shared" : "people.colleague",
    sharedResource: "people" as const, revision: "1", source: "Directory", label: { en: "Check", es: "Ver", ja: "確認" },
    description: "Fixture", terms: "test", example: {},
  };
}

test("People guards reject scope, authority, projection and selector drift", () => {
  for (const op of ["people.colleague.skills", "people.shared.folder", "people.shared.contacts", "people.shared.contact"] as const) {
    const spec = descriptor(op);
    assert.doesNotThrow(() => sharedPeople(spec));
    for (const override of [
      { scope: "Contacts.Read" }, { topic: "mail.shared" }, { path: "/users" }, { operationId: "users.ListContacts" },
      { fields: { ...spec.fields, personalNotes: "string" as const } }, { args: {} }, { consumes: {} }, { skipSelect: true as const },
    ]) assert.throws(() => sharedPeople({ ...spec, ...override }), /Invalid shared People contract/);
  }
});

test("folder checks require current access to exactly the selected member and folder", async () => {
  const { check } = sharedPeople(descriptor("people.shared.folder"));
  const { probe, helpers } = sharedPeople(descriptor("people.shared.contacts"));
  assert(check && probe && helpers?.length === 1);
  const args = { userId: "12345678-1234-4234-8234-123456789abc", folderId: "PrivateFolder=" };
  const selected = { knownFolder: args.folderId };
  const row = { id: args.folderId };
  check(row, selected, "");
  const url = "https://graph.microsoft.com/v1.0/users/" + args.userId + "/contactFolders/PrivateFolder%3D?%24select=id";
  const fingerprint = await probe(args, "", async path => { assert.equal(path, url); return row; });
  assert.match(fingerprint, /^[A-Za-z0-9_-]{43}$/);
  for (const invalid of [{}, { id: "Different" }, { ...row, value: [] }, { ...row, error: {} },
    { ...row, "@odata.nextLink": "private" }, { ...row, "@removed": {} }]) {
    assert.throws(() => check(invalid, selected, ""), { code: "unavailable" });
    await assert.rejects(probe(args, "", async () => invalid), { code: "unavailable" });
  }
  for (const bad of [{ userId: "untrusted" }, { folderId: "../contacts" }]) {
    await assert.rejects(probe({ ...args, ...bad }, "", async () => assert.fail()), { code: "invalid_arguments" });
  }
});
