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
function permissions(page: string, includes: Map<string, string>) {
  const sources = [page];
  for (const [, name] of page.matchAll(/\(\.\.\/includes\/permissions\/([\w.-]+\.md)\)/gi)) {
    if (name) sources.push(includes.get(name) ?? "");
  }
  const scopes = new Set<string>();
  for (const source of sources) {
    for (const row of source.split("\n")) {
      if (!/^\s*\|\s*Delegated \(work or school account\)/i.test(row)) continue;
      for (const name of row.match(/\b[A-Z][\w-]*(?:\.[A-Z][\w-]*)+\b/g) ?? []) scopes.add(name);
    }
  }
  return [...scopes].sort();
}

export function reference(page: string, includes: Map<string, string>) {
  const requests = new Set<string>();
  const examples = new Set<string>();
  let target = requests;
  let http = false;
  for (const line of page.split(/\r?\n/)) {
    const text = line.trim();
    if (/^#{1,6} examples?\b/i.test(text)) target = examples;
    if (/^#{1,6} HTTP requests?\b/i.test(text)) target = requests;
    if (text.startsWith("```")) {
      http = /^```\s*http$/i.test(text);
      continue;
    }
    if (!http) continue;
    const [method, path] = text.replace(/\{[^{}]+\}/g, "{}").split(/\s+/, 2);
    if (!method || !path || !verbs.has(method.toLowerCase()) || !path.startsWith("/")) continue;
    target.add(template(method.toUpperCase(), path.replace(/\?.*/, "")));
  }
  return { requests, examples, scopes: permissions(page, includes) };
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
