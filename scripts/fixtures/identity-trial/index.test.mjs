import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { build } from "esbuild";
import { exportJWK, generateKeyPair, SignJWT } from "jose";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";

const config = role => JSON.parse(readFileSync(new URL(`./${role}/wrangler.example.jsonc`, import.meta.url), "utf8"));
const workflow = config("workflow");
const participant = config("participant");
const verifier = config("verifier");
const pins = { ISSUER: "https://oidc.cloudflare.com/accounts/" + "a".repeat(32), READER: "worker:reader", OBSERVER: "worker:observer" };
const id = "identity-trial-once";

test("only the two participants have native identities and identical private verifier bindings", () => {
  for (const c of [workflow, participant, verifier]) {
    assert.deepEqual(c.routes, []);
    for (const enabled of [c.workers_dev, c.preview_urls, c.logpush, c.observability.enabled]) assert.equal(enabled, false);
    assert.deepEqual(Object.keys(c).filter(k => ![
      "main", "compatibility_date", "compatibility_flags", "workers_dev", "preview_urls", "routes", "logpush",
      "observability", "oidc_tokens", "services", "exports", "vars",
    ].includes(k)), []);
  }
  assert.deepEqual(verifier.vars, { ISSUER: "", READER: "", OBSERVER: "" });
  assert.equal(verifier.services ?? verifier.oidc_tokens ?? verifier.exports, undefined);
  assert.deepEqual(participant.services, [{ binding: "VERIFY", service: "replace-with-trial-verifier", props: { gateway: "scope-ferry" } }]);
  assert.deepEqual(workflow.services, [...participant.services, { binding: "OTHER", service: "replace-with-trial-observer" }]);
  for (const c of [workflow, participant]) {
    assert.deepEqual(c.oidc_tokens, [{ binding: "IDENTITY", audience: "urn:scope-ferry:fixture", alg: "RS256" }]);
    assert.equal(c.vars, undefined);
  }
  assert.deepEqual(workflow.exports, { IdentityTrial: { type: "workflow", name: "replace-with-trial-workflow" } });
});

async function moduleFor(role, c) {
  const { outputFiles } = await build({
    absWorkingDir: import.meta.dirname, entryPoints: [role + "/" + c.main], write: false,
    bundle: true, format: "esm", external: ["cloudflare:workers"],
  });
  const contents = outputFiles[0].text;
  assert.doesNotMatch(contents, /microsoftonline|login\.microsoft|AzureADTokenExchange|console\.|Authorization:|fixture_write/i);
  return [{ type: "ESModule", path: "index.js", contents }];
}

async function trial(t, observer = pins.OBSERVER, configPins = pins) {
  const { privateKey, publicKey } = await generateKeyPair("RS256");
  const jwk = await exportJWK(publicKey);
  const order = [];
  const urls = [];
  const name = workflow.exports.IdentityTrial.name;
  const common = { compatibilityDate: workflow.compatibility_date, outboundService() {
    urls.push("unexpected");
    return new Response(null, { status: 403 });
  } };
  // workerd's local issuer stand-ins generate a fresh signed assertion for every native binding call.
  function identity(name, sub) {
    return {
      ...common, name, modules: true,
      script: `import { WorkerEntrypoint } from "cloudflare:workers";
        export default class extends WorkerEntrypoint {
          async getToken() { return (await this.env.ISSUE.fetch("https://issuer.invalid/")).text(); }
        }`,
      serviceBindings: { ISSUE: async () => {
        order.push(name);
        const iat = Math.floor(Date.now() / 1000);
        const token = await new SignJWT({
          iss: pins.ISSUER, sub, aud: "urn:scope-ferry:fixture", execution: "deployed",
          jti: crypto.randomUUID(), iat, nbf: iat, exp: iat + 300,
        }).setProtectedHeader({ alg: "RS256", kid: "local" }).sign(privateKey);
        return new Response(token);
      } },
    };
  }
  const services = c => Object.fromEntries(c.services.map(s => [s.binding, { name: s.service, props: s.props }]));
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      ...common, name: "reader", modules: await moduleFor("workflow", workflow), compatibilityFlags: workflow.compatibility_flags,
      serviceBindings: { ...services(workflow), IDENTITY: "first" },
      workflows: { RUN: { name, className: "IdentityTrial" } }, workflowExports: { IdentityTrial: { name } },
    }, {
      ...common, name: workflow.services[1].service, modules: await moduleFor("participant", participant),
      compatibilityFlags: participant.compatibility_flags, serviceBindings: { ...services(participant), IDENTITY: "second" },
    }, {
      ...common, name: participant.services[0].service, modules: await moduleFor("verifier", verifier),
      compatibilityFlags: verifier.compatibility_flags, bindings: configPins,
      outboundService(request) {
        urls.push(request.url);
        return Response.json({ keys: [{ ...jwk, kid: "local" }] });
      },
    }, identity("first", pins.READER), identity("second", observer)],
  }));
  t.after(() => runtime.dispose());
  const { RUN } = await runtime.getBindings("reader");
  async function run(options = { id }) {
    const instance = await RUN.create(options);
    const view = await runtime.unsafeIntrospectWorkflowInstance("reader", "IdentityTrial", instance.id);
    try {
      await view.waitForStatus("complete");
      return JSON.parse(JSON.stringify(await view.getOutput()));
    } finally {
      await view.dispose();
    }
  }
  return { run, order, urls };
}

test("private workflow witnesses both identities and repeats the fixed sample read", { timeout: 15000 }, async t => {
  const { run, order, urls } = await trial(t);
  assert.deepEqual(await run(), { first: true, distinct: true, repeat: true });
  assert.deepEqual(order, ["first", "second", "first"]);
  assert.deepEqual([...new Set(urls)], [pins.ISSUER + "/.well-known/jwks.json"]);
});

test("one identity cannot witness distinctness", { timeout: 15000 }, async t => {
  const { run } = await trial(t, pins.READER);
  assert.deepEqual(await run(), { first: true, distinct: false, repeat: true });
});

test("unverified identity cannot be counted as a separate participant", { timeout: 15000 }, async t => {
  const { run } = await trial(t, "worker:unregistered");
  assert.deepEqual(await run(), { first: true, distinct: false, repeat: true });
});

test("empty pins keep the verifier inert and a wrong instance ID makes no calls", { timeout: 15000 }, async t => {
  const { run, order, urls } = await trial(t, pins.OBSERVER, verifier.vars);
  const incomplete = { first: false, distinct: false, repeat: false };
  assert.deepEqual(await run({ id: "other" }), incomplete);
  assert.deepEqual(order, []);
  assert.deepEqual(await run(), incomplete);
  assert.deepEqual(urls, []);
});

test("a parameterized trial makes no calls", { timeout: 15000 }, async t => {
  const { run, order, urls } = await trial(t);
  assert.deepEqual(await run({ id, params: { role: "observer" } }), { first: false, distinct: false, repeat: false });
  assert.deepEqual(order, []);
  assert.deepEqual(urls, []);
});
