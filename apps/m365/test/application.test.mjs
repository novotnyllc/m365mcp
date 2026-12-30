import assert from "node:assert/strict";
import test from "node:test";
import { digest, opaque } from "@m365mcp/broker/src/clients.ts";
import { client, provider } from "@m365mcp/broker/test/provider.mjs";
import { storage } from "@m365mcp/broker/test/storage.mjs";
import { createApplication } from "../src/application.ts";
import { delegatedScopes, levelScopes } from "@m365mcp/graph/src/scopes.ts";
import { abilities, levelFor } from "@m365mcp/graph/src/abilities.ts";

const issuer = "https://fixture.example";
const resource = issuer + "/mcp";
const redirect = "http://127.0.0.1:28822/callback";
const cookie = page => page.headers.getSetCookie()[0].split(";")[0];
const location = page => new URL(page.headers.get("location"));

function setup(t, scopes) {
  const [tid, oid, ...ids] = Array.from({length:5}, () => crypto.randomUUID());
  const apps = {"read-only":ids[0], standard:ids[1], elevated:ids[2]};
  const microsoft = provider(null, { tid, oid, clientId:ids });
  const db = storage();
  t.after(() => db.db.close());
  const requests = [];
  t.mock.method(globalThis, "fetch", (input, init) => {
    const request = new Request(input, init);
    const url = new URL(request.url);
    if (url.origin !== "https://graph.microsoft.com") return microsoft.fetch(request);
    requests.push(request);
    return request.method === "POST" ? new Response(null, {status:202}) : Response.json({value:[]});
  });
  const env = {
    ISSUER:issuer, ENTRA_CLIENT_ID:apps.elevated, ENTRA_READ_CLIENT_ID:apps["read-only"], ENTRA_STANDARD_CLIENT_ID:apps.standard, ENTRA_OIDC:microsoft.assertion, ...microsoft.pins,
    BROKER_KEYS:JSON.stringify({active:"a", keys:{a:opaque()}}),
    BROKER_POLICY:JSON.stringify({version:"test", tenants:{[tid]:{invited:[oid],label:"Sample tenant",scopes}}}),
  };
  const app = createApplication(db, env);
  const verifier = opaque();
  const auth = { client_id:client, redirect_uri:redirect, resource };
  const start = () => app.fetch(new Request(issuer + "/authorize?" + new URLSearchParams({
    ...auth, response_type:"code", code_challenge_method:"S256", code_challenge:digest(verifier), state:"unique-state",
  })));
  const callback = (page, claims = {}) => app.fetch(new Request(microsoft.callback(location(page), claims), {
    headers:{ Cookie:cookie(page) },
  }));
  async function connect(level, chosen = abilities.filter(ability => ["read-only", "standard", "elevated"].indexOf(levelFor([ability])) <= ["read-only", "standard", "elevated"].indexOf(level))) {
    const login = await start();
    assert.equal(login.status, 303);
    assert.equal(location(login).searchParams.get("scope"), "openid profile");
    assert.equal(location(login).searchParams.get("client_id"), apps["read-only"]);
    const page = await callback(login);
    const html = await page.text();
    assert.equal(page.status, 200);
    assert.match(html, /Sample tenant/);
    assert.match(html, /Connector for M365/);
    assert.match(html, /Outlook, Teams, OneDrive and more/);
    assert.match(html, /Not affiliated with Microsoft/);
    assert.match(html, /without asking you again/);
    assert.match(html, /value="mail.edit"/);
    assert.match(html, /value="mail.send"/);
    assert.doesNotMatch(html, / checked/);
    const delegated = await app.fetch(new Request(issuer + "/oauth/consent", {
      method:"POST", headers:{ Origin:issuer, Cookie:cookie(page) },
      body:new URLSearchParams([["csrf",html.match(/name="csrf" value="([^"]+)"/)[1]],["decision","allow"],...chosen.map(value => ["choice",value])]),
    }));
    assert.equal(delegated.status, 303);
    assert.equal(location(delegated).searchParams.get("client_id"), apps[level]);
    const wanted = [...levelScopes[level].map(id => "https://graph.microsoft.com/" + id),"openid","profile","offline_access"].sort();
    assert.deepEqual(location(delegated).searchParams.get("scope").split(" ").sort(), wanted);
    const completed = await callback(delegated);
    assert.equal(completed.status, 303);
    assert.deepEqual(microsoft.calls.at(-1).get("scope").split(" ").sort(), wanted);
    const exchanged = await app.fetch(new Request(issuer + "/token", {method:"POST",body:new URLSearchParams({
      ...auth, grant_type:"authorization_code",code_verifier:verifier,code:location(completed).searchParams.get("code"),
    })}));
    assert.equal(exchanged.status,200);
    const token = (await exchanged.json()).access_token;
    return async (name, input = {}, _meta) => {
      const response = await app.fetch(new Request(resource, {
        method:"POST", headers:{Authorization:"Bearer " + token, "Content-Type":"application/json",
          Accept:"application/json, text/event-stream","Mcp-Protocol-Version":"2025-06-18"},
        body:JSON.stringify({jsonrpc:"2.0", id:1, method:"tools/call", params:{name,arguments:input,_meta}}),
      }));
      assert.equal(response.status,200);
      const result = (await response.json()).result;
      assert.equal(result.isError,false);
      assert.equal(result.content.length, 1);
      assert.equal(result.content[0].type, "text");
      const data = JSON.parse(result.content[0].text);
      if (name === "get_me") assert.deepEqual(result.structuredContent, data);
      else assert.ok(!Object.hasOwn(result, "structuredContent"));
      return data;
    };
  }
  return {requests,connect,callback,start,env,db};
}

test("each level holds exactly its Graph scopes, with no implicit profile lookup or second connector confirmation", async t => {
  const {connect,requests} = setup(t);
  const read = await connect("read-only");
  const me = await read("get_me");
  assert.ok(me.id);
  assert.equal(me.name, "Sample");
  assert.deepEqual((await read("microsoft365_discover")).scopes.toSorted(), levelScopes["read-only"].toSorted());
  assert.equal(requests.length,0);
  const sent = await connect("elevated");
  assert.equal((await sent("get_me")).id, me.id);
  assert.deepEqual((await sent("microsoft365_discover")).scopes.toSorted(), delegatedScopes.toSorted());
  assert.equal(requests.length,0);
  const input = {method:"POST",path:"/v1.0/me/sendMail",body:{message:{subject:"Synthetic"}}};
  assert.equal((await sent("microsoft365_execute",input)).status,202);
  assert.equal(requests.length,1);
  assert.equal(requests[0].url, "https://graph.microsoft.com/v1.0/me/sendMail");
  assert.deepEqual(await requests[0].json(), input.body);
  assert.deepEqual((await read("microsoft365_discover")).scopes.toSorted(), levelScopes["read-only"].toSorted());
  assert.deepEqual((await read("microsoft365_execute",{path:"/v1.0/me/messages"})).body, {value:[]});
  assert.equal(requests.length,2);
});

test("legacy read-only invitations allow new choices without widening the earlier connection", async t => {
  const { connect, requests } = setup(t, levelScopes["read-only"]);
  const read = await connect("read-only");
  const send = await connect("elevated");
  const endpoints = async (call, query) => (await call("microsoft365_discover", { query })).endpoints;
  const messages = await endpoints(read, "GET /v1.0/me/messages");
  assert.ok(messages.some(e => e.method === "GET" && e.path === "/v1.0/me/messages" && e.scopes.includes("Mail.Read")));
  assert.deepEqual(await endpoints(read, "sendMail"), []);
  const sending = await endpoints(send, "sendMail");
  assert.ok(sending.some(e => e.method === "POST" && e.path === "/v1.0/me/sendMail" && e.scopes.includes("Mail.Send")));
  assert.deepEqual(await endpoints(read, "sendMail"), []);
  assert.equal(requests.length, 0);
});

test("client hints never reach Graph or diagnostics, and rejected calls record only their category", async t => {
  const { connect, db, requests } = setup(t);
  const read = await connect("read-only");
  const hints = { threadId:"opaque-thread", turnId:"private-turn", "openai/session":"private-session",
    "openai/userAgent":"client", "openai/userLocation":{city:"private"} };
  assert.deepEqual(await read("get_me", {}, hints), await read("get_me"));
  assert.deepEqual(await read("microsoft365_discover", {}, hints), await read("microsoft365_discover"));
  assert.equal(requests.length, 0);
  const input = {path:"/v1.0/me/messages"};
  assert.equal((await read("microsoft365_execute", input, hints)).status, 200);
  assert.equal(requests.length, 1);
  assert.equal(requests[0].url, "https://graph.microsoft.com/v1.0/me/messages");
  assert.doesNotMatch(JSON.stringify([...requests[0].headers]), /opaque-thread|private-turn|private-session/);
  for (const [invalid, reason] of [
    [null, "mcp_metadata"], [{...hints, "openai/readOnly":"false"}, "mcp_read_only"],
    [{...hints, progressToken:{}}, "mcp_progress"], [{...hints, tenant:"private-tenant"}, "mcp_selector"],
    [{...hints, "io.modelcontextprotocol/clientCapabilities":false}, "mcp_protocol"],
  ]) {
    await assert.rejects(read("get_me", {}, invalid), /400/);
    assert.equal(db.sql.exec("SELECT reason FROM broker_attempts ORDER BY id DESC LIMIT 1").one().reason, reason);
  }
  assert.equal(requests.length, 1);
});

test("an uninvited identity never reaches the scope picker or Graph", async t => {
  const {start,callback,requests} = setup(t);
  const denied = await callback(await start(), {oid:crypto.randomUUID()});
  assert.doesNotMatch(await denied.text(), /name="choice"/);
  assert.equal(requests.length,0);
});

test("missing, repeated or malformed application IDs stop the connector before any stored connection changes", async t => {
  const { env, db, connect } = setup(t);
  await connect("standard");
  const count = () => db.sql.exec("SELECT * FROM broker_records").length;
  const before = count();
  for (const change of [{ ENTRA_READ_CLIENT_ID: undefined }, { ENTRA_STANDARD_CLIENT_ID: "" }, { ENTRA_READ_CLIENT_ID: env.ENTRA_CLIENT_ID },
    { ENTRA_STANDARD_CLIENT_ID: env.ENTRA_READ_CLIENT_ID }]) {
    assert.throws(() => createApplication(db, { ...env, ...change }));
    assert.equal(count(), before);
  }
});

test("calendar editing alone blocks mail that Microsoft's token would allow", async t => {
  const { connect, requests } = setup(t);
  const calendar = await connect("standard", ["calendar.read", "calendar.edit"]);
  assert.deepEqual((await calendar("microsoft365_discover")).abilities, ["calendar.read", "calendar.edit"]);
  await assert.rejects(calendar("microsoft365_execute", { path: "/v1.0/me/messages" }));
  assert.equal(requests.length, 0);
  await calendar("microsoft365_execute", { method: "POST", path: "/v1.0/me/events", body: {} });
  assert.equal(requests.length, 1);
});
