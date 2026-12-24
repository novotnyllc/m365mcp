import endpoints from "./endpoints.json" with { type: "json" };
import { GraphError } from "./transport.ts";
export { delegatedScopes } from "./scopes.ts";

type Hit = { method: string; path: string; scopes: string[] };

function normalize(value: string) {
  return value.toLowerCase().replace(/\{[^{}]+\}/g, "{}");
}

// The index is shortest path first. Scope matches help the caller find an
// endpoint. Only Graph can decide whether the request will succeed.
export function discover(query: string, scopes: readonly string[], readOnly = false) {
  if (typeof query !== "string" || query.length > 256) throw new GraphError("invalid_arguments");
  const words = normalize(query).trim().split(/\s+/);
  const requested = words.find(w => /^(?:get|post|put|patch|delete)$/.test(w));
  const granted = new Set(scopes);
  const exact: Hit[] = [], stable: Hit[] = [], preview: Hit[] = [];
  const selected = words.find(w => w === "beta" || w === "v1.0");
  for (const row of endpoints) {
    if ((requested && requested !== row.method.toLowerCase()) || (readOnly && row.method !== "GET")) continue;
    const matching = row.scopes.filter(s => granted.has(s));
    if (!matching.length) continue;
    for (const version of row.versions) {
      if (selected && version !== selected) continue;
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
