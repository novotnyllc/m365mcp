import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { JSON_SCHEMA, load } from "js-yaml";

const versions = ["v1.0", "beta"];
type Selection = {
  version: string;
  method: string;
  path: string;
  operationId: string;
  documentation: string;
  reason: string;
};
type Policy = {
  selected: Selection[];
  excluded: { method: string; suffix: string; reason: string }[];
};
type Pin = { sha256: string; blob?: string };
const lock: Policy & {
  metadata: Record<string, Pin>;
  docs: Pin & { commit: string; permissions: string; permissionsBlob: string };
  inventory: unknown;
} = JSON.parse(readFileSync(join(import.meta.dirname, "../packages/graph/openapi.lock"), "utf8"));

function sha256(input: string | Buffer) {
  return createHash("sha256").update(input).digest("hex");
}

function blob(input: Buffer) {
  return createHash("sha1").update("blob " + input.length + "\0").update(input).digest("hex");
}

export function verify(input: Buffer, pin: Pin) {
  assert.equal(sha256(input), pin.sha256, "source SHA-256 mismatch");
  if (pin.blob) assert.equal(blob(input), pin.blob, "Git blob mismatch");
  return input;
}

function record(input: unknown): input is Record<string, unknown> {
  return typeof input === "object" && input !== null && !Array.isArray(input);
}

function object(input: unknown) {
  assert(record(input), "expected OpenAPI object");
  return input;
}

// Compare the entire contract, including shared schemas, without depending on key order.
function canonical(_key: string, value: unknown) {
  if (!record(value)) return value;
  return Object.fromEntries(Object.keys(value).sort().map(key => [key, value[key]]));
}

const verbs = new Set(["get", "put", "post", "delete", "options", "head", "patch", "trace"]);
const pathProperties = new Set(["description", "summary", "parameters", "servers"]);

function template(method: string, path: string) {
  return method + " " + path.replace(/\{[^{}]+\}/g, "{}");
}

export function inventory(
  version: string, yaml: string, pages: Map<string, string>, policy: Policy,
  emit: (row: object) => void,
) {
  const document = object(load(yaml, { schema: JSON_SCHEMA }));
  assert.equal(object(document.info).version, version);
  const paths = object(document.paths);
  const selected = policy.selected.filter(s => s.version === version);
  const ids = new Set<string>();
  const templates = new Set<string>();
  const counts = { allow: 0, review: 0, excluded: 0 };
  for (const [path, item] of Object.entries(paths)) {
    assert(path.startsWith("/"), "unexpected path key " + path);
    for (const [verb, operation] of Object.entries(object(item))) {
      if (pathProperties.has(verb) || verb.startsWith("x-")) continue;
      assert(verbs.has(verb), "unsupported path property " + verb);
      const method = verb.toUpperCase();
      const { operationId } = object(operation);
      assert(typeof operationId === "string" && operationId && !ids.has(operationId), "missing or duplicate operationId");
      ids.add(operationId);
      templates.add(template(method, path));
      const allow = selected.find(s => s.method === method && s.path === path);
      const deny = policy.excluded.find(s => s.method === method && path.endsWith(s.suffix));
      if (allow) {
        assert(!deny, "excluded route selected");
        assert.equal(operationId, allow.operationId);
        assert(allow.reason.trim() && allow.documentation.trim(), "missing selection evidence");
      }
      const status = allow ? "allow" : deny ? "excluded" : "review";
      counts[status]++;
      emit({ version, method, path, operationId, status, reason: allow?.reason ?? deny?.reason ?? "No reviewed mapping" });
    }
  }
  assert.equal(counts.allow, selected.length, "missing or duplicate selected route");

  // Documentation templates are hints only. A matching path does not establish equivalence.
  let unmatched = 0;
  let unparsed = 0;
  let pagesForReview = 0;
  for (const [slug, page] of pages) {
    const requests = new Set<string>();
    for (const [, block] of page.matchAll(/^[ \t]*```[ \t]*http[ \t]*\r?\n([\s\S]*?)^[ \t]*```/gim)) {
      if (!block) continue;
      for (const line of block.replace(/\{[^{}\n]+\}/g, "{}").split(/\r?\n/)) {
        const [method, path] = line.trim().split(/\s+/, 2);
        if (!method || !path || !verbs.has(method.toLowerCase()) || !path.startsWith("/")) continue;
        requests.add(template(method.toUpperCase(), path.replace(/\?.*/, "")));
      }
    }
    const missing = [...requests].filter(key => !templates.has(key));
    if (requests.size === 0) unparsed++;
    unmatched += missing.length;
    const bindings = selected.filter(s => s.documentation === slug);
    for (const s of bindings) {
      assert(requests.has(template(s.method, s.path)), "missing documented request in " + slug);
    }
    const linked = bindings.length > 0 && requests.size === bindings.length;
    if (!linked) pagesForReview++;
    emit({ version, documentation: slug, status: linked ? "linked" : "review", missing, unparsed: requests.size === 0 });
  }
  for (const s of selected) assert(pages.has(s.documentation), "missing page " + s.documentation);
  return {
    contract: sha256(JSON.stringify(document, canonical)),
    paths: Object.keys(paths).length, operations: ids.size, ...counts,
    pages: pages.size, pagesForReview, unmatched, unparsed,
  };
}

function check(stable: string, beta: string, archive: string, mode?: string) {
  const dir = mkdtempSync(join(tmpdir(), "graph-catalog-"));
  try {
    const root = "microsoft-graph-docs-contrib-" + lock.docs.commit;
    const api = (v: string) => root + "/api-reference/" + v + "/api";
    const permissions = root + "/" + lock.docs.permissions;
    execFileSync("tar", ["-xzf", "-", "-C", dir, permissions, ...versions.map(api)], {
      input: verify(readFileSync(archive), lock.docs),
    });
    assert.equal(blob(readFileSync(join(dir, permissions))), lock.docs.permissionsBlob);
    assert(lock.selected.every(s => versions.includes(s.version)), "unrecognized selection version");
    const results = versions.map(version => {
      const docs = join(dir, api(version));
      const pages = new Map(readdirSync(docs).filter(name => name.endsWith(".md")).map(name =>
        [name.slice(0, -3), readFileSync(join(docs, name), "utf8")]));
      const pin = lock.metadata[version];
      assert(pin?.blob, "missing metadata pin");
      const bytes = verify(readFileSync(version === "beta" ? beta : stable), pin);
      return [version, inventory(version, bytes.toString(), pages, lock, row => {
        if (mode === "--inventory") console.log(JSON.stringify(row));
      })] as const;
    });
    const summary = Object.fromEntries(results);
    console.error(JSON.stringify(summary, null, 2));
    assert.deepEqual(summary, lock.inventory, "catalog drift requires review");
    if (mode === "--coverage") {
      assert(results.every(([, s]) => !s.review && !s.pagesForReview && !s.unmatched && !s.unparsed), "coverage review incomplete");
    }
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

if (import.meta.main) {
  const [stable, beta, archive, mode, ...extra] = process.argv.slice(2);
  assert(stable && beta && archive && !extra.length && (!mode || mode === "--inventory" || mode === "--coverage"),
    "node scripts/catalog.ts <v1.0.yaml> <beta.yaml> <docs.tar.gz> [--inventory|--coverage]");
  check(stable, beta, archive, mode);
}
