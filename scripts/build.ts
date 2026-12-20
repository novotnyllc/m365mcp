import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { basename, resolve } from "node:path";

const apps = ["apps/m365", "apps/scope-ferry"].filter(
  app => existsSync(resolve(app, "src")) || existsSync(resolve(app, "wrangler.jsonc")),
);
execFileSync(process.execPath, ["scripts/guest.mjs"], { stdio: "inherit" });
for (const cwd of [...apps, "scripts/fixtures/backend"]) {
  execFileSync(process.execPath, [resolve("node_modules/wrangler/bin/wrangler.js"), "deploy", "--dry-run", "--config", "wrangler.jsonc", "--outdir", resolve("dist/workers", basename(cwd))], {
    cwd,
    stdio: "inherit",
  });
}
