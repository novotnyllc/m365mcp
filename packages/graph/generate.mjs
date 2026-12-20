import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { delegatedScopes } from "./src/scopes.ts";

// Offline inputs and licenses are listed in THIRD-PARTY-NOTICES.md.
function input(name, digest) {
  const data = readFileSync(join(process.argv[2], name));
  assert.equal(createHash("sha256").update(data).digest("hex"), digest, "Review updated " + name);
  return data.toString("utf8");
}

const { permissions } = JSON.parse(input("devx-permissions.json",
  "d24378dcc575efec6da35ecccf200731f53a6784cbf26682bbdf19e4d880d197"));
const grants = new Map();
const rows = new Map();

// Compare parameter positions, retaining the service spelling, parameter
// names and string quoting from the versioned OpenAPI path in the result.
function key(method, path) {
  return method + " " + path.toLowerCase().replace(/'?\{[^{}]+\}'?/g, "{}").replace(/\(\)/g, "").replaceAll(", ", ",");
}
for (const scope of delegatedScopes) {
  for (const set of permissions[scope].pathSets) {
    if (!set.schemeKeys.includes("DelegatedWork")) continue;
    for (const method of set.methods) for (const path of Object.keys(set.paths)) {
      if (/[{}]/.test(path.replace(/\{[^{}]+\}/g, ""))) continue;
      const target = key(method, path);
      if (!grants.has(target)) grants.set(target, new Set());
      grants.get(target).add(scope);
    }
  }
}

function add(version, method, path) {
  const scopes = grants.get(key(method, path));
  if (!scopes) return;
  const id = method + " " + path;
  if (!rows.has(id)) rows.set(id, { method, path, versions: [], scopes: [...scopes] });
  const row = rows.get(id);
  if (!row.versions.includes(version)) row.versions.push(version);
}

for (const [version, digest, expected] of [
  ["v1.0", "6e5794f5885c391b0d3cee1d966451f55a283fbf947fcd2c51445ee9d8fe0497", 18243],
  ["beta", "e806689896407722e42169e4ab880b8debc59fc32f1fdc9ab78867d1370dbdb2", 30524],
]) {
  // These pinned files use two spaces for paths and four for methods.
  const yaml = input(version + ".yaml", digest);
  let path, count = 0;
  for (const [, raw, verb] of yaml.matchAll(/^  ('?\/[^\n]+):$|^    (get|post|patch|put|delete):$/gm)) {
    if (raw) {
      path = raw.startsWith("'") ? raw.slice(1, -1).replaceAll("''", "'") : raw;
      continue;
    }
    count++;
    const method = verb.toUpperCase();
    add(version, method, path);

    // OpenAPI puts drive item operations under /drives/{drive-id}. Keep
    // a default-drive selector only if Kibali names that exact path too.
    const prefix = "/drives/{drive-id}/items/{driveItem-id}";
    if (path === prefix || path.startsWith(prefix + "/")) {
      for (const drive of ["/me/drive", "/users/{user-id}/drive"]) {
        add(version, method, path.replace("/drives/{drive-id}", drive));
        // The v1.0 driveItem list-children reference also documents root.
        if (version === "v1.0" && method === "GET" && path === prefix + "/children") {
          add(version, method, drive + "/root/children");
        }
      }
    }
  }
  assert.equal(count, expected, "Unexpected OpenAPI operation count");
}
const data = [...rows.values()].sort((a, b) => a.path.length - b.path.length);
writeFileSync(new URL("./src/endpoints.json", import.meta.url), "[\n" + data.map(r => JSON.stringify(r)).join(",\n") + "\n]\n");
console.log(data.length, "method/path templates across", new Set(data.flatMap(r => r.scopes)).size, "delegated scopes");
