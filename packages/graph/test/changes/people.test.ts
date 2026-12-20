import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { changes } from "../../src/changes/people.ts";
import { reads } from "../../src/reads/people.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const folder = { id: "Folder=", displayName: "Local", wellKnownName: null };
const tag = 'W/"version-one"';
const contact = { id: "Contact=", displayName: "Pat Example", companyName: null, "@odata.etag": tag };
const person = { givenName: "Alex", surname: "Example" };
const rename = { displayName: "New name" };
const inFolder = "beta/me/contactFolders/Folder%3D";
const personal = "v1.0/me/contacts/Contact%3D";
const cases = [
  ["create", "POST", "v1.0/me/contacts", person],
  ["createFolder", "POST", "v1.0/me/contactFolders", rename],
  ["createInFolder", "POST", inFolder + "/contacts", person],
  ["createChildFolder", "POST", inFolder + "/childFolders", rename],
  ["renameFolder", "PATCH", inFolder, rename],
  ["update", "PATCH", personal, rename],
  ["delete", "DELETE", personal, {}],
] as const;

async function fixture(t: TestContext, name: string) {
  const entry = changes.find(item => item.right.id === "people.contacts." + name);
  assert(entry);
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { oid: "subject", tid: "tenant" }, clientId: "client", policyVersion: "policy", lineage: "lineage",
    generation: 1, rev: "rev", revision: 1, rights: [entry.right, ...reads.map(r => r.right)], recheck() {},
    dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: Response[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const next = replies.shift();
    if (!next) throw Error("Lost response");
    return next;
  });
  async function issue(custom: boolean) {
    replies.push(Response.json({ value: [custom ? folder : contact] }));
    const page = await reader.read(grant, custom ? "people.contacts.folders" : "people.contacts.list", {});
    const ref = page.items[0]?.id;
    assert.match(String(ref), /^ref_/);
    return ref;
  }
  return { entry, reader, grant, calls, replies, issue };
}

for (const [name, method, path, body] of cases) {
  test("personal contacts " + name + " reviews exactly the approved fields and dispatches once", async t => {
    const { entry, reader, grant, calls, replies, issue } = await fixture(t, name);
    const custom = path.startsWith(inFolder);
    const item = custom ? folder : path === personal ? contact : undefined;
    const refs = item ? { [custom ? "folderId" : "contactId"]: await issue(custom) } : {};
    const input = { ...refs, ...body };
    assert.deepEqual(entry.right.scopes, ["Contacts.ReadWrite"]);
    assert.equal(entry.requiresProof, !!item);
    for (const key of ["emailAddresses", "personalNotes", "owner", "parentFolderId", "userId", "categories"]) {
      assert.throws(() => entry.plan(grant, { ...input, [key]: "extra" }, reader), { code: "invalid_arguments" });
    }
    assert.throws(() => entry.plan({ ...grant, rights: grant.rights.slice(1) }, input, reader), { code: "unavailable" });
    const plan = entry.plan(grant, input, reader);
    if (item) replies.push(Response.json({ ...item, personalNotes: "PRIVATE", emailAddresses: ["PRIVATE"] }));
    const review = await plan.review();
    assert.equal(typeof review.expiresAt === "number", !!item);
    assert.doesNotMatch(JSON.stringify(review), /PRIVATE|ref_|wellKnownName/);
    const fields = new Map(review.fields.map(field => [field.label, field.value]));
    if (item) {
      const get = calls.at(-1);
      assert.equal(get?.method, "GET");
      assert.equal(get.url, "https://graph.microsoft.com/" + (custom ? inFolder : personal) +
        "?%24select=id%2CdisplayName" + (custom ? "%2CwellKnownName" : ""));
      assert.equal(fields.get(custom ? "folderId" : "contactId"), item.id);
      assert.equal(fields.get("Current displayName"), JSON.stringify(item.displayName));
    } else {
      assert.equal(calls.length, 0);
      assert.equal(fields.get("Destination"), path.slice(4));
    }
    for (const [key, value] of Object.entries(body)) assert.equal(fields.get("New " + key), JSON.stringify(value));
    if (method === "PATCH") assert.match(fields.get("Concurrency") ?? "", /no atomic version check/);
    const response = { ...body, id: method === "POST" ? "New=" : item?.id, ...(custom && { parentFolderId: folder.id }) };
    replies.push(method === "DELETE" ? new Response(null, { status: 204 }) :
      Response.json(response, { status: method === "POST" ? 201 : 200 }));
    const execute = plan.prepare(review, "synthetic");
    assert.throws(() => plan.prepare(review, "synthetic"));
    assert.equal((await execute()).status, method === "DELETE" ? "Accepted" : "Completed");
    const wire = calls.at(-1);
    assert.equal(wire?.method, method);
    assert.equal(wire.url, "https://graph.microsoft.com/" + path);
    assert.equal(wire.headers.get("If-Match"), method === "DELETE" ? tag : null);
    assert.equal(wire.redirect, "manual");
    assert.equal(await wire.text(), method === "DELETE" ? "" : JSON.stringify(body));
    assert.equal(calls.filter(call => call.method !== "GET").length, 1);
  });
}

test("only a still-custom folder with an unchanged name can receive an approved creation", async t => {
  const { entry, reader, grant, calls, replies, issue } = await fixture(t, "createInFolder");
  const folderId = await issue(true);
  const wrong = await issue(false);
  const plan = entry.plan(grant, { folderId, ...person }, reader);
  await assert.rejects(entry.plan(grant, { folderId: wrong, ...person }, reader).review());
  await assert.rejects(entry.plan({ ...grant, generation: 2 }, { folderId, ...person }, reader).review());
  assert.equal(calls.length, 2);
  for (const invalid of [{ wellKnownName: "contacts" }, { wellKnownName: undefined }, { displayName: " " }, { id: "Other" }]) {
    replies.push(Response.json({ ...folder, ...invalid }));
    await assert.rejects(plan.review());
  }
  replies.push(Response.json(folder), Response.json({ ...folder, displayName: "Other" }));
  const approved = await plan.review();
  await plan.review();
  assert.throws(() => plan.prepare(approved, "synthetic"));
  assert(calls.every(request => request.method === "GET"));
});

test("a deletion never falls back to an unconditional retry after a failed version check", async t => {
  const { entry, reader, grant, calls, replies, issue } = await fixture(t, "delete");
  const contactId = await issue(false);
  const plan = entry.plan(grant, { contactId }, reader);
  for (const invalid of [undefined, "", "version", "*"]) {
    replies.push(Response.json({ ...contact, "@odata.etag": invalid }));
    await assert.rejects(plan.review());
  }
  replies.push(Response.json(contact), new Response(null, { status: 412 }));
  const result = await plan.prepare(await plan.review(), "synthetic")();
  assert.deepEqual(result, { status: "Rejected", conflict: true });
  assert.deepEqual(calls.filter(c => c.method !== "GET").map(c => c.headers.get("if-match")), [tag]);
});

test("only reviewed names are submitted and an ambiguous create stays unknown", async t => {
  const { entry, reader, grant, calls } = await fixture(t, "create");
  for (const name of ["", " ", "Test\u202e", "X\nY", "Example ", "x".repeat(129)]) {
    assert.throws(() => entry.plan(grant, { ...person, givenName: name }, reader), { code: "invalid_arguments" });
  }
  const plan = entry.plan(grant, person, reader);
  const review = await plan.review();
  assert.deepEqual(await plan.prepare(review, "synthetic")(), { status: "Unknown" });
  assert.equal(calls.length, 1);
});
