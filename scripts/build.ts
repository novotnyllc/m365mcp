import { execFileSync } from "node:child_process";
import { basename, resolve } from "node:path";

execFileSync(process.execPath, ["scripts/guest.mjs"], { stdio: "inherit" });
for (const cwd of ["apps/m365", "apps/scope-ferry", "scripts/fixtures/backend"]) {
  const out = resolve("dist/workers", basename(cwd));
  execFileSync(process.execPath, [
    resolve("node_modules/wrangler/bin/wrangler.js"), "deploy", "--dry-run",
    "--config", "wrangler.jsonc", "--outdir", out,
  ], { cwd, stdio: "inherit" });
}
