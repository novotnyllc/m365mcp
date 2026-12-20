import assert from "node:assert/strict";
import { createHash, randomBytes, randomUUID } from "node:crypto";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { buildWorker } from "../guest.mjs";
import { Miniflare, Response, convertV4MiniflareOptions } from "miniflare";
import { capture as captureScreen, intercept, launch, signInButton } from "./browser-driver.mjs";
import { provider } from "@m365mcp/broker/test/provider.mjs";
import { approvalChecks, assertMailReferences, mailbox } from "./browser-consent-approvals.mjs";
import { PROGRAM_SEAL } from "../../apps/m365/src/program-version.ts";
import { programRight } from "../../apps/m365/src/program-policy.ts";

// Run with node scripts/test/browser-consent.mjs after installing Playwright's Chromium headless shell.
// Add --expanded to exercise the full static release Worker with every eligible choice,
// or --connection-check to exercise the separate native client with the same scenarios.
const expanded = process.argv.includes("--expanded") ? (await import("../../apps/m365/src/release-selection.ts")).release : null;
const capture = (page, name) => captureScreen(page, name, { viewportOnly: !!expanded });
const issuer = "https://broker.invalid";
const login = "https://login.microsoftonline.com";
const graph = "https://graph.microsoft.com";
const resource = issuer + "/mcp";
const check = process.argv.includes("--connection-check");
const client_id = check ? issuer + "/clients/connection-check.json" : "https://chatgpt.com/oauth/codex/client.json";
function assertClient(text) {
  assert.ok(text.includes(check ? "Connection check" : "Codex"));
  assert.ok(!text.includes(check ? "Codex" : "Connection check"));
}
const redirect_uri = "http://127.0.0.1:45000/callback";
const clientId = randomUUID();
const oid = randomUUID();
const otherUser = randomUUID();
const name = "Alex Example";
const email = "alex@example.invalid";
const first = randomUUID();
const second = randomUUID();
const organizations = { [first]: "Montréal North", [second]: "South" };
const choices = {
  "mail.read": { label: "Read mail", scope: "Mail.Read" },
  "mail.send": { label: "Send new message", scope: "Mail.Send" },
  "mail.editDraft": { label: "Edit existing drafts", scope: "Mail.ReadWrite" },
};
const scopes = expanded?.delegatedScopes ?? ["User.Read", ...Object.values(choices).map(choice => choice.scope)];
const rights = expanded ? [...expanded.rights, programRight, ...expanded.programRights].map(r => r.id)
  : [...Object.keys(choices), "mail.createDraft"];
const policy = { invited: [oid, otherUser], approved: scopes, reviewed: scopes, rights };
const op = "mail.search";
const args = { query: "invoice", limit: 1 };
const opaque = () => randomBytes(32).toString("base64url");

async function worker(microsoft, reads, profiles, mail) {
  const app = resolve(import.meta.dirname, "../../apps/m365");
  const config = JSON.parse(readFileSync(resolve(app, "wrangler.jsonc"), "utf8"));
  const [object] = config.durable_objects.bindings;
  const [oidc] = config.oidc_tokens;
  assert.deepEqual(config.migrations[0].new_sqlite_classes, [object.class_name]);
  assert.equal(oidc.audience, "api://AzureADTokenExchange");
  assert.equal(oidc.alg, "RS256");
  assert.ok(config.compatibility_flags.includes("fetch_redirect_error"));
  const { modules } = await buildWorker({ entryPoints: [resolve(app, expanded ? "src/release.ts" : config.main)] });
  const runtime = { modules: true, compatibilityDate: config.compatibility_date };
  const mailboxes = new Map();
  return new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1",
    workers: [{
      ...runtime, name: config.name, modules, compatibilityFlags: config.compatibility_flags,
      durableObjects: { [object.name]: { className: object.class_name, useSQLite: true } },
      ...(expanded && { workerLoaders: { LOADER: {} } }),
      bindings: {
        ...(expanded && { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "20" }),
        ISSUER: issuer, ENTRA_CLIENT_ID: clientId, ...microsoft.pins,
        BROKER_KEYS: JSON.stringify({ active: "test", keys: { test: opaque() } }),
        BROKER_POLICY: JSON.stringify({ version: "test", tenants: {
          [first]: { ...policy, label: organizations[first] }, [second]: { ...policy, label: organizations[second] },
        } }),
      },
      serviceBindings: { [oidc.binding]: "oidc" },
      async outboundService(request) {
        const url = new URL(request.url);
        if (url.origin === login) {
          const response = await microsoft.fetch(request);
          const data = await response.json();
          if (data.access_token) mailboxes.set("Bearer " + data.access_token, {
            tenant: url.pathname.split("/")[1], scopes: data.scope.split(" "),
          });
          return Response.json(data, { status: response.status });
        }
        const { tenant, scopes } = mailboxes.get(request.headers.get("authorization"));
        assert.ok(tenant === first || tenant === second);
        assert.equal(url.origin, graph);
        if (request.method !== "GET" || url.pathname.startsWith("/v1.0/me/messages/")) {
          assert.equal(tenant, first);
          return mail.fetch(request, scopes);
        }
        if (url.pathname === "/v1.0/me") {
          profiles.push([tenant, "user"]);
          assert.equal(url.searchParams.get("$select"), "id,displayName,mail");
          return Response.json({ id: oid, displayName: name, mail: email });
        }
        if (url.pathname === "/v1.0/organization") {
          profiles.push([tenant, "organization"]);
          assert.equal(url.searchParams.get("$select"), "id,displayName");
          return Response.json({ value: [{ id: tenant, displayName: "  " + organizations[tenant].normalize("NFD") + "  " }] });
        }
        assert.ok(scopes.includes(graph + "/Mail.Read"));
        assert.equal(url.pathname, "/v1.0/me/messages");
        if (!url.searchParams.has("$search")) {
          assert.equal(tenant, first);
          assert.deepEqual(Object.fromEntries(url.searchParams), {
            "$select": "id,conversationId,subject,from,receivedDateTime,isRead", "$top": "5",
          });
          assert.ok(scopes.includes(graph + "/Mail.ReadWrite"));
          const { id, conversationId, subject } = mail.current;
          return Response.json({ value: [{
            id, conversationId, subject, receivedDateTime: "2025-01-01T00:00:00Z", isRead: true, from: null,
          }] });
        }
        reads.push(tenant);
        assert.equal(url.searchParams.get("$search"), '"invoice"');
        assert.equal(url.searchParams.get("$top"), "1");
        const next = !url.searchParams.has("$skip");
        url.searchParams.set("$skip", "1");
        return Response.json({
          value: [{
            id: next ? "one" : "two", conversationId: "thread", subject: "Invoice " + (next ? "1 " : "2 ") + tenant,
            receivedDateTime: "2025-01-01T00:00:00Z", isRead: false, from: null,
          }],
          ...(next && { "@odata.nextLink": url.href }),
        });
      },
    }, {
      ...runtime, name: "oidc",
      script: `import { WorkerEntrypoint } from "cloudflare:workers";
        export default class extends WorkerEntrypoint {
          async getToken() { return (await this.env.ISSUE.fetch("https://fixture.invalid/")).text(); }
        }`,
      serviceBindings: { ISSUE: async () => new Response(await microsoft.assertion.getToken()) },
    }],
  }));
}

function form(send, path, fields, headers) {
  return send(path, { method: "POST", headers, body: new URLSearchParams(fields) });
}

async function connect(browser, send, microsoft, tid, { mode, right = "mail.read" }) {
  const requested = right === "mail.editDraft" ? [right, "mail.read"] : [right];
  const delegatedScopes = requested.map(id => choices[id].scope);
  const page = await browser.newPage({ locale: "en-US" });
  page.setDefaultTimeout(5000);
  const state = opaque();
  const code_verifier = opaque();
  const params = new URLSearchParams({
    resource, client_id, redirect_uri, state, scope: "mcp", response_type: "code",
    code_challenge_method: "S256", code_challenge: createHash("sha256").update(code_verifier).digest("base64url"),
  });
  let legs = 0;
  try {
    await intercept(page, async (url, { method, headers, postData }) => {
      if (url.origin === issuer) return send(url.pathname + url.search, { method, headers, body: postData });
      if (url.origin === login) {
        assert.equal(method, "GET");
        const delegated = ++legs === 2;
        assert.equal(url.pathname, "/" + (delegated ? tid : "organizations") + "/oauth2/v2.0/authorize");
        const expected = ["openid", "profile"];
        if (delegated) expected.push("offline_access", graph + "/User.Read", ...delegatedScopes.map(scope => graph + "/" + scope));
        assert.deepEqual(url.searchParams.get("scope").split(" ").sort(), expected.sort());
        const location = microsoft.callback(url.href, { tid, oid: delegated && mode === "switch" ? otherUser : oid });
        return new Response(null, { status: 303, headers: { location } });
      }
      assert.equal(url.origin + url.pathname, redirect_uri);
      assert.equal(method, "GET");
      return new Response("Complete");
    });
    const start = await page.goto(issuer + "/authorize?" + params);
    assert.equal(start.status(), 200);
    if (mode === "cancel") {
      const startText = await page.locator("main").innerText();
      assert.ok(startText.includes("Productivity Connector") && startText.includes("Connect your Microsoft 365 work account."));
      assert.ok(startText.includes("For Microsoft 365"));
      assertClient(startText);
      await capture(page, "mail-start");
    }
    const [cookie] = await page.context().cookies();
    assert.ok(cookie.name.startsWith("__Host-") && cookie.httpOnly && cookie.secure && cookie.sameSite === "Lax");
    const csrf = await page.locator('input[name="csrf"]').inputValue();
    const headers = { Origin: issuer, Cookie: cookie.name + "=" + cookie.value };
    async function denied(token, h) {
      const response = await form(send, "/oauth/consent", { csrf: token, decision: "allow" }, h);
      assert.equal(response.status, 400);
      assert.equal((await response.json()).error, "invalid_request");
    }
    await denied(csrf, { Origin: issuer });
    await denied(opaque(), headers);
    await denied(csrf, { ...headers, Origin: "https://foreign.invalid" });

    const allow = page.locator('button[value="allow"]');
    await allow.click();
    assert.equal(legs, 1);
    await denied(csrf, headers);
    if (expanded) {
      assert.equal(await page.locator('input[name="right"]').count(), rights.length);
      await page.locator('[data-workload="mail"] [data-expand]').click();
    }
    if (mode === "cancel") await capture(page, "mail-picker");
    const choice = id => page.getByRole("checkbox", { name: choices[id].label }).and(page.locator('input[value="' + id + '"]'));
    assert.ok((await page.locator("main").textContent()).includes(tid));
    assert.equal(await page.locator(".account").getByText(organizations[tid], { exact: true }).textContent(), organizations[tid]);
    for (const id of requested) {
      assert.equal(await choice(id).isChecked(), false);
      await choice(id).check();
    }
    await allow.click();
    const review = await page.locator("main").innerText();
    assertClient(review);
    for (const scope of delegatedScopes) assert.ok(review.includes(scope));
    if (mode === "cancel") {
      await capture(page, "mail-review");
      await page.getByRole("button", { name: "Edit choices" }).click();
      assert.ok(await choice(right).isChecked());
      await page.locator('input[value="mail.send"]').check();
      await allow.click();
      assert.ok((await page.locator("main").innerText()).includes("Mail.Send"));
      await page.locator('button[value="cancel"]').click();
    } else await allow.click();
    const result = new URL(page.url());
    if (mode === "switch") {
      assert.equal(legs, 2);
      assert.equal(result.origin + result.pathname, issuer + "/oauth/callback");
      assert.match(await page.locator("body").innerText(), /temporarily_unavailable|invalid_request/);
      await capture(page, "wrong-account");
      return;
    }
    assert.equal(result.origin + result.pathname, redirect_uri);
    assert.equal(result.searchParams.get("state"), state);
    assert.equal(result.searchParams.get("iss"), issuer);
    if (mode === "cancel") {
      assert.equal(legs, 1);
      assert.equal(result.searchParams.get("error"), "access_denied");
      assert.ok(!result.searchParams.has("code"));
      return;
    }
    assert.equal(legs, 2);
    const code = result.searchParams.get("code");
    assert.ok(code);
    const exchange = await form(send, "/token", {
      resource, client_id, grant_type: "authorization_code", redirect_uri, code,
      code_verifier: mode === "bad-pkce" ? opaque() : code_verifier,
    });
    if (mode === "bad-pkce") {
      assert.equal(exchange.status, 400);
      assert.equal((await exchange.json()).error, "invalid_grant");
      return;
    }
    assert.equal(exchange.status, 200);
    return exchange.json();
  } finally {
    await page.close();
  }
}

async function rpc(send, tokens, method, params, status = 200) {
  const response = await send("/mcp", {
    method: "POST",
    headers: {
      Authorization: "Bearer " + tokens.access_token, "MCP-Protocol-Version": "2025-06-18",
      Accept: "application/json, text/event-stream", "Content-Type": "application/json",
    },
    body: JSON.stringify({ jsonrpc: "2.0", method, params, id: 1 }),
  });
  assert.equal(response.status, status);
  if (status === 401) {
    assert.ok(response.headers.get("www-authenticate").includes(issuer + "/.well-known/oauth-protected-resource/mcp"));
    return;
  }
  assert.match(response.headers.get("cache-control"), /no-store/);
  const envelope = await response.json();
  assert.equal(envelope.id, 1);
  assert.ok(envelope.result);
  return envelope.result;
}

test("Chromium consent and two same-name accounts through the M365 SQLite Worker", async t => {
  const microsoft = provider(null, { tid: first, oid, name: "Login Name", clientId });
  // Force a real upstream renewal during client refresh, while keeping the first read valid.
  microsoft.fields = { expires_in: 300 };
  const reads = [];
  const profiles = [];
  const mail = mailbox();
  const mf = await worker(microsoft, reads, profiles, mail);
  t.after(() => mf.dispose());
  const browser = await launch();
  t.after(() => browser.close());
  const send = (path, init) => mf.dispatchFetch(issuer + path, { ...init, redirect: "manual" });
  async function signIn(tid, { mode, right } = {}) {
    const tokens = await connect(browser, send, microsoft, tid, { mode, right });
    const expected = mode === "cancel" || mode === "switch" ? [] : [[tid, "user"], [tid, "organization"]];
    assert.deepEqual(profiles.splice(0), expected);
    return tokens;
  }
  const call = (tokens, name, input = {}) => rpc(send, tokens, "tools/call", { name, arguments: input });
  const search = (tokens, rev, cursor) => call(tokens, "microsoft365_execute", { rev, op, args, cursor });
  const refresh = ({ refresh_token }) => form(send, "/token", { resource, client_id, grant_type: "refresh_token", refresh_token });
  async function inspect(tokens, tid) {
    const { tools } = await rpc(send, tokens, "tools/list", {});
    assert.deepEqual(tools.map(tool => tool.name).sort(), ["get_me", "microsoft365_discover", "microsoft365_execute"]);
    const account = (await call(tokens, "get_me")).structuredContent;
    assert.deepEqual(profiles, []);
    assert.deepEqual(account, { id: account.id, name, email, nickname: organizations[tid] });
    assert.ok(account.id);
    const discovery = await call(tokens, "microsoft365_discover", { topic: "mail.messages" });
    const text = discovery.content[0].text;
    assert.ok(text.includes(op));
    const rev = /^rev (\S+)\n/.exec(text)?.[1];
    assert.ok(rev);
    return { id: account.id, rev };
  }
  async function read(tokens, rev, expected, cursor) {
    const result = await search(tokens, rev, cursor);
    assert.equal(result.isError, false);
    const page = JSON.parse(result.content[0].text);
    assert.equal(page.items[0].subject, "Invoice " + (cursor ? "2 " : "1 ") + expected);
    assertMailReferences(page.items[0]);
    assert.equal(page.complete, !!cursor);
    return page;
  }

  async function reviewApproval({ approvalUrl, intentId }, decision, verify, locale = "en-US") {
    const page = await browser.newPage({ viewport: { width: 390, height: 844 }, isMobile: true, colorScheme: "dark", locale });
    const prefix = locale === "en-US" ? "" : locale + "-";
    const foreign = await browser.newPage({ viewport: { width: 320, height: 640 }, isMobile: true, locale: "en-US" });
    let submitted;
    const writes = mail.writes.length;
    async function route(url, { method, headers, postData }) {
      if (url.origin === login) {
        assert.equal(url.pathname, "/organizations/oauth2/v2.0/authorize");
        assert.equal(url.searchParams.get("scope"), "openid profile");
        const location = microsoft.callback(url.href, { tid: first, oid: decision === "switch" ? otherUser : oid });
        return new Response(null, { status: 303, headers: { location } });
      }
      assert.equal(url.origin, issuer);
      const init = { method, headers, body: postData };
      if (method === "POST") submitted = init;
      return send(url.pathname + url.search, init);
    }
    try {
      for (const tab of [page, foreign]) {
        tab.setDefaultTimeout(5000);
        await intercept(tab, route);
        assert.equal((await tab.goto(approvalUrl)).status(), 200);
        assert.ok(!(await tab.locator("main").textContent()).includes(intentId));
      }
      const signIn = await signInButton(page, locale);
      assertClient(await page.locator("main").innerText());
      if (decision === "cancel") {
        await capture(page, prefix + "approval-start");
        if (locale === "en-US") {
          await signInButton(foreign, locale);
          await capture(foreign, "approval-start");
        }
      }
      await signIn.click();
      if (decision === "switch") {
        assert.ok(!(await page.locator("main").textContent()).includes(intentId));
        assert.match(await page.locator("body").innerText(), /invalid_request/);
        await capture(page, "approval-wrong-account");
        return;
      }
      const text = await page.locator("main").textContent();
      assert.ok(text.includes(first) && text.includes(client_id) && text.includes(intentId));
      assertClient(await page.locator("main").innerText());
      assert.equal(await page.locator("main img, main script").count(), 0);
      await verify(page);
      if (decision === "cancel") {
        const acknowledgment = await page.locator('input[name="acknowledgment"]').count();
        const label = prefix + (acknowledgment ? "acknowledgment" : "send-approval");
        await capture(page, label);
        await page.locator('button[value="allow"]').scrollIntoViewIfNeeded();
        await capture(page, label + "-confirm");
      } else if (await page.getByRole("button", { name: "Update draft" }).isVisible()) {
        await capture(page, "draft-approval");
      }
      // A copied confirmation token must fail in a different cookie jar.
      const csrf = await page.locator('input[name="csrf"]').inputValue();
      await foreign.locator('input[name="csrf"]').evaluate((field, value) => field.value = value, csrf);
      await foreign.locator('button[value="allow"]').click();
      assert.match(await foreign.locator("body").innerText(), /invalid_request/);
      assert.equal(mail.writes.length, writes);
      await page.locator(`button[value="${decision}"]`).click();
      const result = await page.locator("body").innerText();
      assertClient(result);
      if (decision === "cancel") await capture(page, prefix + "canceled");
      if (result.includes("Completed")) await capture(page, "completed");
      if (result.includes("Not sent")) await capture(page, "stale");
      if (result.includes("Unknown")) await capture(page, "unknown");
      if (/Accepted|Aceptado|受付済み/.test(result)) await capture(page, prefix + "accepted");
      assert.equal((await send("/oauth/consent", submitted)).status, 400);
      return result;
    } finally {
      await Promise.all([page.close(), foreign.close()]);
    }
  }

  const a = await signIn(first);
  const b = await signIn(second);
  const profileA = await inspect(a, first);
  const profileB = await inspect(b, second);
  assert.notEqual(profileA.id, profileB.id);
  assert.notEqual(profileA.rev, profileB.rev);
  assert.deepEqual(reads, []);
  const { cursor } = await read(a, profileA.rev, first);
  assert.ok(cursor);
  assert.equal((await search(b, profileA.rev)).isError, true);
  assert.equal((await search(b, profileB.rev, cursor)).isError, true);
  assert.deepEqual(reads, [first]);
  await read(b, profileB.rev, second);

  const evict = () => mf.unsafeEvictDurableObject("m365mcp", "M365Broker", { name: "authority" });
  await evict();
  const before = microsoft.calls.length;
  const rotation = await refresh(a);
  assert.equal(rotation.status, 200);
  const renewed = await rotation.json();
  assert.notEqual(renewed.access_token, a.access_token);
  assert.notEqual(renewed.refresh_token, a.refresh_token);
  assert.equal(microsoft.calls.length, before + 1);
  assert.equal(microsoft.calls.at(-1).get("grant_type"), "refresh_token");
  assert.deepEqual(await inspect(renewed, first), profileA);
  await read(renewed, profileA.rev, first, cursor);
  const revoked = await form(send, "/revoke", { resource, client_id, token: renewed.refresh_token });
  assert.equal(revoked.status, 200);
  for (const token of [a, renewed]) {
    await rpc(send, token, "tools/list", {}, 401);
    const rejected = await refresh(token);
    assert.equal(rejected.status, 400);
    assert.equal((await rejected.json()).error, "invalid_grant");
  }
  await signIn(first, { mode: "cancel" });
  await signIn(first, { mode: "switch" });
  await signIn(first, { mode: "bad-pkce" });
  await rpc(send, renewed, "tools/list", {}, 401);
  const fresh = await signIn(first);
  const again = await inspect(fresh, first);
  assert.equal(again.id, profileA.id);
  assert.notEqual(again.rev, profileA.rev);
  assert.equal((await search(fresh, profileA.rev)).isError, true);
  assert.equal((await search(fresh, again.rev, cursor)).isError, true);
  assert.deepEqual(await inspect(b, second), profileB);
  const foreign = await read(b, profileB.rev, second);
  await read(fresh, again.rev, first);
  assert.deepEqual(reads, [first, second, first, second, first]);
  assert.deepEqual(profiles, []);
  await t.test("Independent review of sends and draft edits", async () => {
    const sibling = await signIn(first, { right: "mail.send" });
    const sender = await signIn(first, { right: "mail.send" });
    const editor = await signIn(first, { right: "mail.editDraft" });
    await approvalChecks({
      mail, call, sender, sibling, editor, reader: fresh, foreignId: foreign.items[0].id, review: reviewApproval, evict,
    });
    assert.deepEqual(reads, [first, second, first, second, first]);
    assert.deepEqual(profiles, []);
  });
  assert.equal(new Set(microsoft.calls.map(body => body.get("client_assertion"))).size, microsoft.calls.length);
});
