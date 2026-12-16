// Node 26, openssl and a preinstalled Chromium headless shell. No tenant or browser profile is used.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { randomBytes } from "node:crypto";
import { once } from "node:events";
import http from "node:http";
import https from "node:https";
import { setTimeout as delay } from "node:timers/promises";
import { chromium } from "playwright-core";
import { installActions } from "../../sidecar/src/http/action-routes.ts";
import { listenerDigest, revision } from "../../sidecar/src/catalog.ts";
import policy from "../../infra/m365-permissions.json" with { type: "json" };
import scopes from "../../infra/m365-scopes.lock.json" with { type: "json" };
import { parseConfig } from "../../sidecar/src/config.ts";
import { challenge, random } from "../../sidecar/src/crypto/pkce.ts";
import { createApp, initialize } from "../../sidecar/src/http/server.ts";
import { env, oid, tid } from "../../sidecar/test/fixtures.ts";
import { Memory } from "../../sidecar/test/memory.ts";

async function listen(server) {
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  return "https://127.0.0.1:" + server.address().port;
}

let step = "generating the ephemeral TLS certificate";
async function exercise(browser, tls, scenario, javaScriptEnabled) {
  // Give each case fresh cookies, storage and rate limits.
  step = "starting the test servers";
  const sidecar = https.createServer(tls);
  const calls = [];
  const listener = http.createServer(async (req, res) => {
    let body = "";
    for await (const chunk of req) body += chunk;
    const { id, params } = JSON.parse(body);
    calls.push({ params, token: req.headers.authorization });
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({
      jsonrpc: "2.0", id, result: {
        content: [{ type: "text", text: JSON.stringify({ message: "OK!" }) }], _meta: { http_status: 202 },
      },
    }));
  });
  const client = https.createServer(tls);
  const page = await browser.newPage({
    ignoreHTTPSErrors: true, javaScriptEnabled,
    viewport: { width: 390, height: 844 }, colorScheme: "dark",
  });
  page.setDefaultTimeout(8000);
  try {
    const origin = await listen(sidecar);
    const target = await listen(client);
    const client_id = target + "/metadata";
    const redirect_uri = target + "/done";
    let returned, post, decision, refreshes = 0;
    const listenerURL = (await listen(listener)).replace("https:", "http:");
    client.on("request", (req, res) => {
      returned = { params: new URL(req.url, target).searchParams, referer: req.headers.referer };
      res.end("Done");
    });
    const config = parseConfig({
      ...env,
      PRESETS: JSON.stringify([{ name: "Read-Only", origin: "http://127.0.0.1:1" }, { name: "Full Access", origin: listenerURL }]),
      PUBLIC_BASE_URL: origin, ALLOWED_HOSTS: new URL(origin).host,
      MASTER_KEYS: JSON.stringify({ current: randomBytes(32).toString("base64") }),
      ALLOWED_SCOPES: scopes.join(" "), ENTRA_SCOPES: scopes.join(" "),
      M365_LISTENER_DIGEST: scenario === "generic" ? undefined : listenerDigest,
      PERMISSION_GROUPS: scenario === "generic" ? undefined : JSON.stringify(policy),
    });
    // Exercise historical grants after validating the pinned deployment profile.
    if (scenario !== "compact") config.M365_LISTENER_DIGEST = undefined;
    const identity = { tid, oid, label: "Test account", refresh: random(), access: random(), expires: Math.floor(Date.now() / 1000) + 3600 };
    const runtime = await initialize(config, new Memory(), () => true, {
      authorize: () => ({ url: new URL("/callback?code=test", origin), nonce: random(), verifier: random() }),
      exchange: async () => identity,
      authorizeAction: () => ({ url: new URL("/callback?code=action", origin), nonce: random(), verifier: random() }),
      exchangeAction: async () => ({ tid, oid, label: "alex@example.org", expires: identity.expires, access: "synthetic-action" }),
      refresh: async () => { refreshes++; return identity; },
    });
    installActions(runtime);
    runtime.resolver.resolve = async () => ({ client_id, redirect_uris: [redirect_uri] });
    const app = createApp(config, Promise.resolve(runtime), () => {});
    sidecar.on("request", (req, res) => {
      if (req.method === "POST" && req.url.startsWith("/consent/")) post = req.headers;
      if (req.method === "POST" && req.url === "/actions/decision") decision = req.headers;
      app.emit("request", req, res);
    });
    await page.route("**/*", route =>
      [origin, target].includes(new URL(route.request().url()).origin) ? route.continue() : route.abort(),
    );

    step = "opening the browser consent page";
    const code_verifier = random();
    const params = new URLSearchParams({
      client_id, redirect_uri, response_type: "code", code_challenge_method: "S256",
      code_challenge: challenge(code_verifier), state: "client-state",
    });
    if (scenario === "send") params.set("scope", policy.groups.find(g => g.id === "send").write.scopes.join(" "));
    if (scenario === "combined") params.set("scope", "Mail.ReadWrite");
    if (scenario === "full-scopes") {
      const full = scopes.filter(s => !Object.values(policy.supersedes).includes(s));
      assert.equal(full.length, 65);
      params.set("scope", full.join(" "));
    }
    await page.goto(origin + "/authorize?" + params);
    assert(new URL(page.url()).pathname.startsWith("/consent/"));

    step = "checking the permission controls";
    const button = value => page.locator('button[value="' + value + '"]');
    const quick = value => page.locator('.quick button[data-set="' + value + '"]');
    const radio = (id, level) => page.locator('input[name="access.' + id + '"][value="' + level + '"]');
    const mail = page.locator("details.section").filter({ has: radio("mail", "none") });
    assert(await page.locator(".identity").getByText(/A public client ID cannot prove which app is listening on this port/).isVisible());
    if (scenario === "read") {
      await page.setViewportSize({ width: 375, height: 812 });
      const shortcuts = await quick("write").boundingBox();
      const footer = await page.locator("footer").boundingBox();
      assert(shortcuts && footer && shortcuts.y + shortcuts.height <= footer.y);
    }
    if (["manual", "narrow", "section"].includes(scenario)) {
      await mail.locator("summary").first().press("Enter");
      assert(await radio("mail", "read").isVisible());
    }
    if (scenario === "compact") {
      await page.locator(".processing summary").press("Enter");
      assert(await page.getByText(/entire program/).isVisible());
      for (const colorScheme of ["light", "dark"]) {
        await page.emulateMedia({ colorScheme });
        assert(await page.locator(".processing").isVisible());
      }
      await quick("read").press("Enter");
      assert(await radio("mail","read").isChecked());
      assert(await page.getByText(/Azure can run all code/).isVisible());
      assert(await page.locator("#read-warning").isVisible());
      const warnings = await page.locator("#read-warning").innerText();
      assert(warnings.includes("Files.ReadWrite") && warnings.includes("Tasks.ReadWrite"));
      assert.equal(await radio("mail","write").count(), 0);
      assert.equal(await radio("shared-send","write").count(), 0);
      await quick("write").press("Enter");
      assert(await radio("calendars","write").isChecked());
      assert(await radio("send","write").isChecked());
    } else if (scenario === "generic") {
      assert.equal(await page.locator('input[name="preset"]:checked').count(), 0);
      await page.locator('input[name="preset"]').first().check();
    } else if (scenario === "combined" || scenario === "send") {
      assert.equal(await page.locator("[data-set]").count(), 0);
      assert.equal(await page.getByRole("radiogroup").count(), 1);
      await page.getByRole("radio", { name: scenario === "send" ? "Allow" : "Read & write" }).check();
    } else if (scenario === "section") {
      const disclosure = "Read & write includes “Send mail” and “Send from shared mailboxes”.";
      assert(await page.locator(".quick").getByText(disclosure, { exact: true }).isVisible());
      assert(await mail.locator(".local").getByText(disclosure, { exact: true }).isVisible());
      await mail.locator('button[data-set="write"]').press("Enter");
      assert(await radio("send", "write").isChecked() && await radio("shared-send", "write").isChecked());
      assert(await radio("advanced", "none").isChecked() && await radio("files", "none").isChecked());
      await mail.locator('button[data-set="read"]').press("Enter");
      assert(await radio("send", "none").isChecked() && await radio("shared-send", "none").isChecked());
      await mail.locator(".scopes summary").first().press("Enter");
      assert(await mail.getByText("Mail.Read", { exact: true }).first().isVisible());
    } else if (javaScriptEnabled) {
      assert(await button("approve").isDisabled());
      await quick(scenario === "read" ? "read" : "write").click();
      assert(await radio("advanced", "none").isChecked());
      if (scenario === "read") {
        await page.locator("#review summary").press("Enter");
        const details = await page.locator("#selected").innerText();
        assert(details.includes("Read-only tools that require Microsoft write permissions"));
        assert(details.includes("Read-only tools (29)") && details.includes("Mail and drafts"));
        assert((await page.locator("#review").innerText()).includes("90-day expiry"));
        assert(!details.includes("Send mail") && !details.includes("Across all areas"));
        assert(details.includes("Files.ReadWrite") && details.includes("Tasks.ReadWrite"));
        assert(!details.includes("Files.Read.All"));
      }
      if (scenario === "full-scopes") {
        const cross = page.locator("details.section").filter({ has: radio("advanced", "none") });
        await cross.locator("summary").first().press("Enter");
        await radio("advanced", "read").check();
        await mail.locator("summary").first().press("Enter");
        await radio("mail", "none").check();
        assert(await radio("advanced", "read").isDisabled());
        assert(await radio("advanced", "none").isChecked());
        await radio("mail", "write").check();
        await radio("advanced", "read").check();
        assert(!(await radio("advanced", "write").isChecked()));
      }
      if (scenario === "full" || scenario === "narrow") {
        await page.locator("#review summary").press("Enter");
        const review = await page.locator("#review").innerText();
        assert(review.includes("Mailbox rules") && review.includes("File sharing"));
        assert(review.includes("your own mailbox and any other mailbox you can edit"));
        assert(review.includes("even when “Send mail” is off"));
        assert(review.includes("your own calendars and any others you can edit"));
        assert(review.includes("files in SharePoint libraries") && review.includes("SharePoint document library items"));
        await page.locator("#review summary").press("Enter");
        const cross = page.locator("details.section").filter({ has: radio("advanced", "none") });
        await cross.locator("summary").first().press("Enter");
        await radio("advanced", "write").click();
        assert(await radio("advanced", "write").isChecked());
        assert(await page.locator("#full").isVisible());
        assert((await page.locator("#full").innerText()).includes("after this client disconnects"));
      }
      assert(await radio("send", scenario === "read" ? "none" : "write").isChecked());
      if (scenario === "narrow") {
        await radio("send", "none").click();
        assert(await radio("advanced", "none").isChecked());
        await radio("advanced", "read").click();
        await radio("mail", "none").click();
        assert(await radio("advanced", "none").isChecked());
      }
    } else if (scenario === "manual") {
      assert.equal(await page.locator("#review summary").innerText(), "Review connection details");
      await radio("mail", "read").click();
      await radio("send", "write").click();
    }

    step = "posting the browser decision";
    const submit = () => Promise.all([
      page.waitForResponse(r => r.request().method() === "POST"),
      button(scenario === "cancel" ? "cancel" : "approve").click(),
    ]);
    let [response] = await submit();
    assert(post.origin === origin && (!post.referer || post.referer === origin + "/"));
    if (scenario === "empty") {
      assert(response.status() === 400 && !returned && !refreshes);
      assert(await page.getByRole("alert").isVisible());
      await radio("mail", "read").click();
      [response] = await submit();
    }
    assert(response.status() === 302 && !returned.referer);
    const { params: result } = returned;
    assert(result.get("state") === "client-state" && result.get("iss") === origin);
    if (scenario === "cancel") {
      assert(result.get("error") === "access_denied" && !result.has("code") && !refreshes);
      return;
    }
    step = "redeeming the authorization code";
    assert(refreshes === 1 && result.has("code"));
    const token = await page.request.post(origin + "/token", {
      form: { client_id, redirect_uri, grant_type: "authorization_code", code: result.get("code"), code_verifier },
      maxRedirects: 0,
    });
    assert(token.status() === 200 && (await token.json()).access_token);
    if (scenario === "compact") {
      for (const approve of [false, true]) {
        step = "checking the private action page and keyboard decision";
        // Give the synthetic browser the same admission windows as a human.
        await delay(1050);
        const rpc = async args => {
          const response = await page.request.post(origin + "/mcp", {
            headers: { authorization: "Bearer " + (await token.json()).access_token },
            data: { jsonrpc: "2.0", id: 1, method: "tools/call", params: { name: "execute", arguments: args } },
          });
          return (await response.json()).result.structuredContent;
        };
        const pending = await rpc({
          kind: "direct", revision, operation: "send-mail", requestId: random(),
          arguments: {
            to: "guest@example.invalid", subject: "Résumé • رسالة يوم الثلاثاء",
            text: "שלום, धन्यवाद. Thanks for joining us.\n\nThe next meeting is Friday at 10. <Review before sharing>",
          },
        });
        assert.equal(pending.status, "pending");
        await page.goto(pending.approvalUrl);
        assert.equal(await page.getByText("guest@example.invalid").count(), 0);
        await page.getByRole("button", { name: "Sign in to review" }).press("Enter");
        assert(await page.getByText("guest@example.invalid").isVisible());
        assert(await page.getByText("alex@example.org", { exact: true }).isVisible());
        assert(await page.getByText(/outgoing email address is unverified/).isVisible());
        assert(await page.getByText(/outside your organization/).isVisible());
        assert(await page.getByText(/<Review before sharing>/).isVisible());
        assert(await page.getByText("Résumé • رسالة يوم الثلاثاء").isVisible());
        assert.equal(await page.locator("dd.body").textContent(), "שלום, धन्यवाद. Thanks for joining us.\n\nThe next meeting is Friday at 10. <Review before sharing>");
        assert.equal(calls.length, 0);
        for (const [width, height, colorScheme] of [[375, 812, "dark"], [1280, 900, "light"]]) {
          await page.setViewportSize({ width, height });
          await page.emulateMedia({ colorScheme });
          assert(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth));
          assert(await page.getByRole("button", { name: "Send email" }).isVisible());
        }
        await page.keyboard.press("Tab");
        assert(await page.getByRole("button", { name: "Cancel" }).evaluate(el => el === document.activeElement));
        if (approve) await page.keyboard.press("Tab");
        await page.keyboard.press("Enter");
        await page.getByRole("heading", { name: approve ? "Request accepted" : "Request declined" }).waitFor();
        assert(decision.origin === origin && (!decision.referer || decision.referer === origin + "/"));
        assert.equal(calls.length, Number(approve));
        assert.deepEqual(await rpc({ kind: "status", ticket: pending.ticket }), {
          status: approve ? "completed" : "declined",
        });
      }
      assert.equal(calls[0].params.name, "send-mail");
      assert.equal(calls[0].token, "Bearer synthetic-action");
    }
  } finally {
    for (const server of [sidecar, client, listener]) {
      server.closeAllConnections();
      server.close();
    }
    await page.close();
  }
}

let browser, current;
try {
  const bundle = execFileSync("openssl", [
    "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-days", "1", "-subj", "/CN=127.0.0.1",
    "-keyout", "-", "-out", "-",
  ], { stdio: ["ignore", "pipe", "ignore"] });
  step = "launching headless Chromium (install the shell or set M365_CHROMIUM_PATH)";
  browser = await chromium.launch({
    headless: true, executablePath: process.env.M365_CHROMIUM_PATH || undefined,
    args: ["--no-proxy-server", "--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1"],
  });
  for (const name of ["compact", "empty", "manual", "cancel", "generic", "read", "full", "narrow", "section", "send", "combined", "full-scopes"]) {
    current = name;
    await exercise(browser, { key: bundle, cert: bundle }, name, !["empty", "manual", "cancel"].includes(name));
    console.log("Consent passed", name);
  }
} catch {
  // Playwright errors can include callback URLs, request bodies and cookies.
  console.error("Browser consent failed while", step, current ?? "");
  process.exitCode = 1;
} finally {
  await browser?.close();
}
