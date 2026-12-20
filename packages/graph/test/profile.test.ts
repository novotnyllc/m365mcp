import assert from "node:assert/strict";
import test, { type TestContext } from "node:test";
import { profileLabels, signInProfile } from "../src/profile.ts";

const identity = { tid: "tenant", oid: "owner", name: "Signed user", email: "claim@example.test", nickname: "Approved" };
const me = { id: identity.oid, displayName: " サム ", mail: "sam@example.test", userPrincipalName: "PRIVATE" };
const org = { value: [{ id: identity.tid, displayName: "Example", verifiedDomains: ["PRIVATE"] }] };

function fixture(t: TestContext, respond: (path: string) => Response) {
  const requests: Request[] = [];
  let live = true;
  let checked = false;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    assert.ok(checked);
    requests.push(request);
    return respond(new URL(request.url).pathname);
  });
  async function dispatch<T>(prepare: (bearer: string) => () => Promise<T>) {
    const start = prepare("synthetic");
    if (!live) throw Error("withdrawn");
    checked = true;
    const response = start();
    checked = false;
    const data = await response;
    if (!live) throw Error("withdrawn");
    return data;
  }
  return { requests, dispatch, revoke() { live = false; } };
}

test("sign-in dispatches only two minimal User.Read lookups and returns sanitized display labels", async t => {
  const { requests, dispatch } = fixture(t, path => Response.json(path === "/v1.0/me" ? me : org));
  assert.deepEqual(await signInProfile(identity, dispatch), { name: "サム", email: "sam@example.test", nickname: "Example" });
  assert.deepEqual(requests.map(r => r.url), [
    "https://graph.microsoft.com/v1.0/me?$select=id,displayName,mail",
    "https://graph.microsoft.com/v1.0/organization?$select=id,displayName",
  ]);
  for (const request of requests) {
    assert.equal(request.method, "GET");
    assert.equal(request.headers.get("authorization"), "Bearer synthetic");
    assert.equal(request.redirect, "manual");
    assert.equal(request.body, null);
  }
});

test("only a restricted organization permits the policy fallback, never a login email", async t => {
  const { dispatch } = fixture(t, path => path === "/v1.0/me"
    ? Response.json({ ...me, displayName: "<fake>", mail: null, userPrincipalName: "other@example.test" })
    : new Response("PRIVATE", { status: 403 }));
  assert.deepEqual(await signInProfile(identity, dispatch), { name: "Signed user", nickname: "Approved" });
  assert.deepEqual(await signInProfile({ ...identity, nickname: undefined }, dispatch), { name: "Signed user" });
});

test("foreign identities, extra organizations, continuation links and provider failures never downgrade", async t => {
  let user = Response.json({});
  let organization = Response.json({});
  const { requests, dispatch } = fixture(t, path => path === "/v1.0/me" ? user : organization);
  for (user of [Response.json({ ...me, id: "foreign" }), Response.redirect("https://other.test"),
    new Response("PRIVATE", { status: 403 }), Response.json({ ...me, mail: "x".repeat(17_000) }),
    new Response('{"id":"other","id":"owner"}', { headers: { "content-type": "application/json" } })]) {
    await assert.rejects(signInProfile(identity, dispatch), { message: "provider_error" });
  }
  assert.ok(requests.every(r => new URL(r.url).pathname === "/v1.0/me"));
  for (organization of [Response.json({ value: [] }), Response.json({ value: [{ id: "foreign" }] }),
    Response.json({ value: [...org.value, ...org.value] }), Response.json({ ...org, "@odata.nextLink": "PRIVATE" }),
    new Response("PRIVATE", { status: 401 }), Response.redirect("https://other.test")]) {
    user = Response.json(me);
    await assert.rejects(signInProfile(identity, dispatch), { message: "provider_error" });
  }
});

test("withdrawal during the first call prevents further lookup or release", async t => {
  const { revoke, requests, dispatch } = fixture(t, () => {
    revoke();
    return Response.json(me);
  });
  await assert.rejects(signInProfile(identity, dispatch), /withdrawn/);
  assert.equal(requests.length, 1);
});

test("display projection drops identity keys and unsafe or overlong labels", () => {
  assert.deepEqual(profileLabels(identity), { name: identity.name, email: identity.email, nickname: identity.nickname });
  for (const bad of ["x\u202ey", "x\ny", "<script>", "x".repeat(81), 1]) {
    assert.deepEqual(profileLabels({ name: bad, email: "x\ny@example.test", nickname: bad }), {});
  }
});
