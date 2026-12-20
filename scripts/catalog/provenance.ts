import type { Evidence, Source } from "./families.ts";

// This key finds review candidates only. Keep method, argument names and overloads.
// Never use it to grant scopes, bind a transport, or replace the original selector.
function workbookShape(path: string) {
  const suffix = /^\/(?:drives\/\{\}\/items\/\{\}|(?:me|users\/\{\})\/drive\/(?:items\/\{\}|root:\/\{\}:)|drive\/items\/\{\})\/workbook(\/.*|$)$/i.exec(path)?.[1];
  if (suffix === undefined) return;
  return suffix.toLowerCase()
    .replaceAll("range(<address>)", "range(address={})")
    .replaceAll("'<address>'", "{}")
    .replaceAll("'{}'", "{}")
    .replace(/\(\)(?=\/|$)/g, "")
    .replace(/\(count=n\)/g, "(count={})")
    .replace(/\b(width|height)=\d+(?=[,)])/g, "$1={}")
    .replace(/fittingmode='fit'\)/g, "fittingmode={})");
}

function shape(source: Source) {
  if (!source.path || !source.method || source.topic !== "Excel") return;
  const suffix = workbookShape(source.path.replace(/\{[^{}]+\}/g, "{}"));
  if (suffix !== undefined) return source.version + " " + source.method + " " + suffix;
}

function route(version: string, method: string, path: string) {
  return version + " " + method + " " + path;
}

export function provenance({ sources, unsupported, pageScopes, operationEvidence }: Evidence) {
  const byId = new Map(sources.map(s => [s.id, s]));
  const exact = Map.groupBy(sources, source => source.method && source.path
    ? route(source.version, source.method, source.path) : undefined);
  const workbooks = Map.groupBy(sources, shape);
  return sources.map(source => {
    const pages = source.kind === "documentation" ? [source.documentation] : source.documentation;
    const references = pages.map(slug => {
      const id = source.version + ":api/" + slug + ".md";
      const scopes = pageScopes.get(id) ?? [];
      return { id, scopes, workAccount: unsupported?.has(id) ? "unsupported" : scopes.length ? "candidate" : "unknown" };
    });
    const counterpart = source.version === "beta" ? "v1.0" : "beta";
    const alternates = source.method && source.path
      ? exact.get(route(counterpart, source.method, source.path))?.map(row => row.id) ?? [] : [];
    const twins = source.kind === "documentation" && source.method && source.path
      ? exact.get(route(source.version, source.method, source.path))?.filter(r => r.id !== source.id).map(r => r.id) ?? [] : [];
    const navigation = source.kind === "operation" ? source.grouped.flatMap(path =>
      exact.get(route(source.version, source.method, path))?.filter(r => r.id !== source.id).map(r => r.id) ?? []) : [];
    const scopeConflicts = [...twins, ...alternates].filter(id => {
      const other = byId.get(id);
      return other && source.scopes.length && other.scopes.length && !other.scopes.some(s => source.scopes.includes(s));
    });
    const key = shape(source);
    const related = key ? workbooks.get(key)?.filter(r => r.kind !== source.kind).map(r => r.id) : undefined;
    return {
      sourceId: source.id, topic: source.topic, references, operationEvidence: operationEvidence?.get(source.id),
      ...(scopeConflicts.length && { scopeConflicts }),
      alternates, twins, navigation, workbookCandidates: related,
      evidence: !references.length ? "generated-unlinked" :
        references.every(r => r.workAccount === "unsupported") ? "delegation-unsupported" :
        references.some(r => r.workAccount === "candidate") ? "scope-candidate" : "unknown",
    };
  });
}
