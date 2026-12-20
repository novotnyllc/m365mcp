import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { resolve } from "node:path";

for (const app of ["m365", "scope-ferry"]) {
  const cwd = resolve("apps", app);
  if (!existsSync(resolve(cwd, "src")) && !existsSync(resolve(cwd, "wrangler.jsonc"))) continue;
  execFileSync("wrangler", ["deploy", "--dry-run", "--config", "wrangler.jsonc", "--outdir", resolve("dist/workers", app)], {
    cwd,
    stdio: "inherit",
  });
}
