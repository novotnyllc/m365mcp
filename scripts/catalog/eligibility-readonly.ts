import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";

export type ReadOnlyNavigation = {
  parent: string; property: string; resource: string; methods: readonly string[];
};

function section(page: string, heading: string) {
  const matches = page.split(/\r?\n(?=## )/).filter(part => part.split(/\r?\n/, 1)[0]?.trim() === "## " + heading);
  assert(matches.length === 1 && matches[0], "missing or ambiguous " + heading);
  return matches[0].split(/\r?\n/).slice(1).map(line => line.trim()).filter(Boolean);
}

// The container Methods tables also cover child creation and copy actions.
// Pin the destination of each supported POST and leave those actions alone.
const noteActions = new Map([
  ["notebook-getnotebookfromweburl", "/onenote/notebooks/GetNotebookFromWebUrl"],
  ["notebook-post-sectiongroups", "/onenote/notebooks/{}/sectionGroups"],
  ["notebook-post-sections", "/onenote/notebooks/{}/sections"],
  ["notebook-copynotebook", "/onenote/notebooks/{}/copyNotebook"],
  ["sectiongroup-post-sectiongroups", "/onenote/sectionGroups/{}/sectionGroups"],
  ["sectiongroup-post-sections", "/onenote/sectionGroups/{}/sections"],
  ["section-post-pages", "/onenote/sections/{}/pages"],
  ["section-copytonotebook", "/onenote/sections/{}/copyToNotebook"],
  ["section-copytosectiongroup", "/onenote/sections/{}/copyToSectionGroup"],
  ["onenote-post-notebooks", "/onenote/notebooks"],
  ["onenote-post-pages", "/onenote/pages"],
]);

function checkMethods(page: string, expected: readonly string[], source: Source, evidence: Evidence) {
  const rows = section(page.replace(/<!--[\s\S]*?-->/g, ""), "Methods");
  assert(/^\|\s*Method\s*\|/i.test(rows[0] ?? "") && /^\|[\s:|-]+$/.test(rows[1] ?? ""), "invalid Methods table");
  const methods = rows.slice(2).map(line => {
    const slug = /^\|\s*\[[^\]]+\]\(\.\.\/api\/([\w-]+)\.md\)\s*\|/.exec(line)?.[1];
    assert(slug, "unrecognized method entry " + line);
    return slug;
  });
  assert(expected.length > 0 && new Set(expected).size === expected.length, "expected a distinct method inventory");
  assert.deepEqual(methods.sort(), [...expected].sort(), "changed target methods");
  for (const slug of methods) {
    const key = source.version + ":api/" + slug + ".md";
    const requests = evidence.apiRequests?.get(key);
    assert(requests?.size, "missing method evidence " + key);
    const child = noteActions.get(slug);
    for (const request of requests) {
      if (child) {
        assert(["PATCH", "DELETE"].includes(source.method ?? "") && request.startsWith("POST ") && request.endsWith(child),
          "changed OneNote child action " + request);
        continue;
      }
      // Planner details can be updated in place. This cannot disprove PATCH
      // or creation, and applies only to a separately reviewed deletion.
      assert(request.startsWith("GET ") || (source.method === "DELETE" && slug.startsWith("planner") && request.startsWith("PATCH ")),
        "conflicting target method " + request);
    }
  }
}

export function targetSlug(version: string, { parent, resource }: ReadOnlyNavigation) {
  if (resource === "Stream") return parent.toLowerCase();
  return version === "v1.0" && resource === "onenoteResource" ? "resource" : resource.toLowerCase();
}

// Bind the documented method set to an exact, typed read-only relationship.
// This is a guard for independently reviewed source groups. It does not decide
// that a read-only reference to a resource forbids editing the resource.
export function assertReadOnlyNavigation(evidence: Evidence, source: Source, expected: ReadOnlyNavigation) {
  const { parent, property, resource, methods } = expected;
  const stream = resource === "Stream";
  const verbs = stream ? ["PUT", "DELETE"] : ["DELETE", "PATCH", "POST"];
  assert(source.kind === "operation" && verbs.includes(source.method) &&
    source.id === source.version + ":" + source.operationId && ["v1.0", "beta"].includes(source.version),
    "expected generated mutation");
  assert(!source.documentation.length && !source.scopes.length && !evidence.operationEvidence?.get(source.id)?.url,
    "unexpected operation evidence " + source.id);
  const model = evidence.models?.get(source.id);
  assert(model?.parent === "microsoft.graph." + parent, "changed navigation parent " + source.id);
  const target = "microsoft.graph." + resource;
  const post = source.method === "POST";
  const deletion = source.method === "DELETE";
  const member = source.path.endsWith("/" + property + "/{" + resource + "-id}");
  assert(post ? source.path.endsWith("/" + property) : member || source.path.endsWith("/" + property),
    "unexpected navigation path " + source.id);
  if (stream) {
    const content = property === "content" && ["callRecording", "callTranscript"].includes(parent);
    assert(content || (property === "metadataContent" && parent === "callTranscript"), "unreviewed stream target");
    assert(!member && !model.target && !model.request && source.body === !deletion &&
      model.response === (content && !deletion ? model.parent : undefined), "changed stream model " + source.id);
  } else assert(model.target === (post ? target + "CollectionResponse" : target) &&
    (deletion ? !source.body && !model.request && !model.response :
      source.body && model.request === target && model.response === target), "changed target model " + source.id);

  const prefix = source.version + ":resources/";
  const owner = evidence.resourcePages?.get(prefix + parent.toLowerCase() + ".md");
  const slug = targetSlug(source.version, expected);
  const page = evidence.resourcePages?.get(prefix + slug + ".md");
  assert(owner && page, "missing read-only resource evidence");
  const rows = section(owner, stream ? "Properties" : "Relationships").map(line => line.split("|").map(cell => cell.trim()))
    .filter(fields => fields[1] === property);
  const row = rows[0];
  assert(rows.length === 1 && row?.[2] && /(?:^|\. +)Read-only\.(?: |$)/.test(row[3] ?? ""), "missing read-only relationship " + property);
  const type = /^\[([\w]+)\]\((?:\.\.\/resources\/)?([\w]+)\.md\)( collection)?$/.exec(row[2]);
  // Stable notebook and section group tables capitalize the link label.
  const label = source.version === "v1.0" && ["notebook", "sectionGroup", "group"].includes(parent) &&
    ["onenote", "sectionGroup", "onenoteSection"].includes(resource) ? resource.charAt(0).toUpperCase() + resource.slice(1) : resource;
  assert(stream ? row[2] === "Stream" : type?.[1] === label && type[2]?.toLowerCase() === slug &&
    Boolean(type[3]) === (post || member), "changed relationship type " + property);
  checkMethods(page, methods, source, evidence);

  // A documented mutation may use a shorter parent selector than the generated
  // operation. Compare the terminal parent, relationship and item, including
  // examples, before accepting that this is only generated navigation.
  const path = source.path.replace(/\{[^}]+\}/g, "{}").toLowerCase();
  const tail = path.split("/").slice(member ? -4 : -3).join("/");
  assert(evidence.apiRequests?.size, "missing API templates");
  for (const [id, requests] of evidence.apiRequests) {
    if (!id.startsWith(source.version + ":api/")) continue;
    for (const request of requests) {
      if (!request.startsWith(source.method + " ")) continue;
      const route: string = request.slice(source.method.length + 1).toLowerCase().replace(/\/$/, "");
      assert(route !== path && !route.endsWith("/" + tail), "contrary request " + id + " " + request);
    }
  }
}
