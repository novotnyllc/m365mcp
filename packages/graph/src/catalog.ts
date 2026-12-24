import endpoints from "./endpoints.json" with { type: "json" };
import { GraphError } from "./transport.ts";
import { abilities, needs, type Ability } from "./abilities.ts";
export { delegatedScopes } from "./scopes.ts";

type Hit = { method: string; path: string; scopes: string[] };

function normalize(value: string) {
  return value.toLowerCase().replace(/\{[^{}]+\}/g, "{}");
}

// The index is shortest path first. Scope matches help the caller find an
// endpoint. Only Graph can decide whether the request will succeed.
export function discover(query: string, scopes: readonly string[], selected: readonly Ability[] = abilities) {
  if (typeof query !== "string" || query.length > 256) throw new GraphError("invalid_arguments");
  const words = normalize(query).trim().split(/\s+/);
  const requested = words.find(w => /^(?:get|post|put|patch|delete)$/.test(w));
  const granted = new Set(scopes);
  const exact: Hit[] = [], stable: Hit[] = [], preview: Hit[] = [];
  const chosen = words.find(w => w === "beta" || w === "v1.0");
  for (const row of endpoints) {
    if (requested && requested !== row.method.toLowerCase()) continue;
    const matching = row.scopes.filter(s => granted.has(s));
    if (!matching.length) continue;
    // Suggest only what this connection can send. Search depends on the body, so leave it to the named tools.
    if (selected.length < abilities.length && !needs({ method: row.method as "GET" }, new URL("https://graph.microsoft.com/v1.0" +
      row.path.replace(/'?\{[^{}]+\}'?/g, "id")))?.every(ability => selected.includes(ability))) continue;
    for (const version of row.versions) {
      if (chosen && version !== chosen) continue;
      const path = "/" + version + row.path;
      const text = normalize([row.method, path, ...matching].join(" "));
      if (!words.every(w => text.includes(w))) continue;
      const entry = { method: row.method, path, scopes: matching };
      if (words.includes(normalize(path)) || words.includes(normalize(row.path))) exact.push(entry);
      else (version === "beta" ? preview : stable).push(entry);
      break;
    }
  }
  return [...exact, ...stable, ...preview].slice(0, 12);
}
