// Only --download permits public requests. The catalog remains fully offline.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { verify } from "../catalog.ts";
import { calculatorModels } from "./provenance-drive-calculators.ts";

const lock = JSON.parse(readFileSync(join(import.meta.dirname, "../../packages/graph/openapi.lock"), "utf8"));
const metadata = "3b4f454d217534ce29fe01d4132dd17a3ce3f415";
const docs = "bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1";
const base = "https://raw.githubusercontent.com/microsoftgraph/msgraph-metadata/" + metadata + "/";
assert.equal(lock.metadata.commit, metadata);
assert.equal(lock.docs.commit, docs);
assert.equal(lock.docs.archive, "https://codeload.github.com/microsoftgraph/microsoft-graph-docs-contrib/tar.gz/" + docs);

type Input = { name: string; url: string; pin: { sha256: string; blob?: string } };
export const inputs: Input[] = [
  ...(["v1.0", "beta"] as const).flatMap(v => [
    { name: v + ".yaml", url: base + "openapi/" + v + "/openapi.yaml", pin: lock.metadata[v] },
    { name: v + "-Prod.csdl", url: base + "schemas/" + v + "-Prod.csdl", pin: calculatorModels[v] },
  ]),
  { name: "docs.tar.gz", url: lock.docs.archive, pin: lock.docs },
];

async function download(url: string) {
  const options = { redirect: "error", credentials: "omit", signal: AbortSignal.timeout(120_000) } as const;
  const response = await fetch(url, options);
  assert.equal(response.status, 200, "cannot fetch " + url);
  return Buffer.from(await response.arrayBuffer());
}

// Never replace an operator's files. A present but invalid cache entry fails
// immediately. Snapshot verified bytes in a private directory for the CLI.
export async function stage(input: Input, dir: string, cache?: string, fetchMissing?: (url: string) => Promise<Buffer>) {
  const path = cache && join(cache, input.name);
  const local = path && existsSync(path);
  let data: Buffer;
  if (local) data = readFileSync(path);
  else {
    assert(fetchMissing, "missing offline input " + input.name);
    data = await fetchMissing(input.url);
  }
  writeFileSync(join(dir, input.name), verify(data, input.pin), { flag: "wx", mode: 0o600 });
}

if (import.meta.main) {
  const [mode, cache, ...extra] = process.argv.slice(2);
  assert(!extra.length && ((mode === "--offline" && cache) || mode === "--download"),
    "node scripts/catalog/audit.ts --offline <input-dir> | --download [verified-cache-dir]");
  const dir = mkdtempSync(join(tmpdir(), "catalog-replay-"));
  try {
    for (const input of inputs) await stage(input, dir, cache, mode === "--download" ? download : undefined);
    execFileSync(process.execPath, [join(import.meta.dirname, "../catalog.ts"), join(dir, "v1.0.yaml"),
      join(dir, "beta.yaml"), join(dir, "docs.tar.gz"), "--drive-calculators"], { stdio: "inherit" });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
