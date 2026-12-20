import { scope } from "./scope.ts";
import assert from "node:assert/strict";

export const verbs = new Set(["get", "put", "post", "delete", "options", "head", "patch", "trace"]);

export function template(method: string, path: string) {
  return method + " " + path.replace(/\{[^{}]+\}/g, "{}");
}

export type Omission = {
  version: string; documentation: string; request: string;
  status: "review" | "excluded" | "example"; reason: string;
};

// Only collect candidate scope names from delegated work rows. Tables can contain
// conditions and alternatives, so this evidence must never generate a grant.
// Tables that list account types as columns tie each scope to one resource, so
// they are left unread instead of being attributed to every request on the page.
function permissions(page: string, includes: Map<string, string>) {
  const sources = [page];
  for (const [, name] of page.matchAll(/\(\.\.\/includes\/permissions\/([\w.-]+\.md)\)/gi)) {
    if (name) sources.push(includes.get(name) ?? "");
  }
  const scopes = new Set<string>();
  const workRows: string[] = [];
  for (const source of sources) {
    for (const row of source.split("\n")) {
      if (!/^\s*\|\s*Delegated \(work or school account\)/i.test(row)) continue;
      workRows.push(row);
      for (const word of row.replace(/<[^>]*>/g, " ").split(/[\s,;|]+/)) {
        // A whole word must be the name. A fragment such as Read.All is not a scope.
        const name = word.replace(/^[`*]+|[`*.]+$/g, "");
        if (/^[A-Za-z][\w-]+(?:\.[A-Z][\w-]*)+$/.test(name)) scopes.add(name);
      }
    }
  }
  const unsupported = workRows.length > 0 && workRows.every(row => {
    const cells = row.split("|").slice(2).map(c => c.trim()).filter(Boolean);
    return cells.length > 0 && cells.every(c => /^not supported\.?$/i.test(c));
  });
  return { scopes: [...scopes].sort(), unsupported };
}

// Normalization is limited to notation: placeholder names, query strings, a missing
// leading slash and the service root of the same version. Aliases, letter case,
// function arguments and trailing slashes stay exactly as documented.
function request(text: string, version?: string) {
  const [method, raw, ...extra] = text.replace(/\{[^{}]+\}/g, "{}").replace(/\?.*/, "").trim().split(/\s+/);
  if (!method || !raw || !verbs.has(method.toLowerCase())) return;
  const [, absolute, release, rest] = /^(https:\/\/graph\.microsoft\.com\/)(v1\.0|beta)(\/.+)$/i.exec(raw) ?? [];
  // A URL for another version or host is evidence for a different service.
  if (raw.includes("://") && (!absolute || !version || release !== version)) return;
  // Prose can start with a verb, so a path without its slash must stand alone.
  const path = rest ?? (raw.startsWith("/") ? raw : /^[A-Za-z][\w.-]*\//.test(raw) && !extra.length ? "/" + raw : "");
  return path && template(method.toUpperCase(), path);
}

export function reference(page: string, includes: Map<string, string>, version?: string) {
  const requests = new Set<string>();
  const examples = new Set<string>();
  let target = requests;
  let exampleDepth = 0;
  let section = false;
  let open = false;
  let active = false;
  for (const line of page.split(/\r?\n/)) {
    const text = line.trim();
    const heading = !open && /^(#{1,6})\s/.exec(text);
    if (heading && heading[1]) {
      const depth = heading[1].length;
      if (depth <= exampleDepth && !text.includes("](#tab/")) exampleDepth = 0;
      if (/^#+\s+examples?\b/i.test(text)) {
        exampleDepth ||= depth;
        target = examples;
      }
      section = !exampleDepth && /^#+\s+HTTP requests?\b/i.test(text);
      if (section) target = requests;
    }
    if (text.startsWith("```")) {
      const language = text.slice(3).trim().toLowerCase();
      // Interactive examples carry sample identifiers. An unlabeled block is a
      // request list only directly under the request heading.
      active = language === "http" || (language === "msgraph-interactive" && target === requests) ||
        (!language && !open && section);
      open = language ? true : !open;
      continue;
    }
    if (!active) continue;
    // Elsewhere an absolute URL is a sample or a related call on another resource.
    const key = request(text, section ? version : undefined);
    if (key) target.add(key);
  }
  return { requests, examples, ...permissions(page, includes) };
}

export function reconcile(
  version: string, documentation: string, requests: Set<string>, templates: Set<string>,
  exceptions: Omission[],
) {
  const decisions = exceptions.filter(e => e.version === version && e.documentation === documentation);
  const missing = [...requests].filter(request => !templates.has(request));
  if (!requests.size) missing.push("<no relative request template>");
  const handled = new Set<string>();
  for (const decision of decisions) {
    assert(missing.includes(decision.request) && !handled.has(decision.request), "stale or duplicate documentation exception");
    assert(["excluded", "example", "review"].includes(decision.status) && decision.reason.trim(), "invalid documentation decision");
    handled.add(decision.request);
  }
  return missing.map(request => {
    const decision = decisions.find(d => d.request === request);
    const path = request.slice(request.indexOf(" ") + 1);
    const { topic, subgroup, reason } = path.startsWith("/") ? scope(path)
      : { topic: "Cross-workload review", subgroup: "Unparsed documentation", reason: undefined };
    return {
      request, topic, subgroup,
      status: decision?.status ?? (reason ? "excluded" : "review"),
      reason: decision?.reason ?? reason ?? "No template in this OpenAPI version",
    };
  });
}
