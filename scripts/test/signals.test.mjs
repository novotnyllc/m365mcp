import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { test } from 'node:test';
import { build } from 'esbuild';
import { convertV4MiniflareOptions, Miniflare } from 'miniflare';
import { opaque } from '@m365mcp/broker/src/clients.ts';

const root = resolve(import.meta.dirname, '../..');
const instructions = readFileSync(resolve(root, 'docs/security/signals.md'), 'utf8');
const query = instructions.split('```sql\n')[1].split('```')[0];

for (const app of ['m365', 'scope-ferry']) {
  test(app + ' workerd exposes only the standard denial while operator SQL counts callbacks', async t => {
    const path = resolve(root, 'apps', app);
    const config = JSON.parse(readFileSync(resolve(path, 'wrangler.jsonc'), 'utf8'));
    const binding = config.durable_objects.bindings.find(b => b.name === 'BROKER');
    assert.ok(config.migrations.some(m => m.new_sqlite_classes.includes(binding.class_name)));
    assert.ok(instructions.includes(binding.class_name));
    // Run inspection inside a test-only subclass. No RPC method or HTTP route returns the counters.
    const { outputFiles } = await build({
      stdin: {
        resolveDir: path,
        contents: `
          import worker, { ${binding.class_name} as Authority } from './${config.main}';
          export default worker;
          export class Probe extends Authority {
            #calls = 0;
            constructor(ctx, env) {
              const unavailable = () => { throw new Error('Unexpected dispatch'); };
              super(ctx, { ...env, ENTRA_OIDC: { getToken: unavailable },
                BACKEND_OIDC: { getToken: unavailable }, BACKEND: { fetch: unavailable } });
              this.store = ctx.storage;
            }
            async fetch(request) {
              const response = await super.fetch(request);
              const row = this.store.sql.exec(${JSON.stringify(query)}).one();
              if (row.reason !== 'callback_binding' ||
                row.total !== ++this.#calls ||
                row.day_utc !== new Date().toISOString().slice(0, 10) || !await this.store.getAlarm()) {
                throw new Error('Missing counter or alarm');
              }
              return response;
            }
          }`,
      },
      bundle: true, format: 'esm', write: false, external: ['node:*', 'cloudflare:*'],
    });
    const issuer = 'https://broker.example';
    const runtime = new Miniflare(convertV4MiniflareOptions({
      cf: false, host: '127.0.0.1', modules: true,
      compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
      script: outputFiles[0].text, durableObjects: { BROKER: { className: 'Probe', useSQLite: true } },
      bindings: {
        ISSUER: issuer, ENTRA_CLIENT_ID: crypto.randomUUID(), BACKEND_APP_ID: crypto.randomUUID(),
        BROKER_POLICY: JSON.stringify({ version: 'fixture', tenants: {} }),
        BROKER_KEYS: JSON.stringify({ active: 'test', keys: { test: opaque() } }),
      },
      outboundService() { throw new Error('Unexpected outbound request'); },
    }));
    t.after(() => runtime.dispose());
    for (let attempt = 0; attempt < 2; attempt++) {
      const response = await runtime.dispatchFetch(issuer + '/oauth/callback?state=unbound');
      assert.equal(response.status, 400);
      assert.deepEqual(await response.json(), { error: 'invalid_request' });
    }
  });
}
