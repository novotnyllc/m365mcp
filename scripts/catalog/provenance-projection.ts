import { calendarChecks } from "../../packages/graph/src/calendar-guard.ts";
import { fileChecks } from "../../packages/graph/src/file-evidence.ts";
import { workbookFields } from "../../packages/graph/src/workbook.ts";
import type { Transport } from "./resolution.ts";

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

function object(value: unknown) {
  return record(value) ? value : {};
}

function stable(_key: string, value: unknown) {
  return record(value) ? Object.fromEntries(Object.keys(value).sort().map(key => [key, value[key]])) : value;
}

// Inspect only direct JSON reads. Derived projections and binary payloads
// require a separate proof. Treat ambiguous unions and cycles as unresolved.
export function projectionIndex(reads: readonly Transport[]) {
  const paths = Map.groupBy(reads.filter(t => t.method === "GET"), t => t.path);
  const entries = new Map<string, Map<string, string>>();
  function capture(sourceId: string, path: string, operation: Record<string, unknown>, components: unknown) {
    const matching = paths.get(path);
    if (!matching) return;
    const schemas = object(object(components).schemas);
    const responses = object(object(components).responses);
    function resolve(value: unknown, seen = new Set<string>()): Record<string, unknown> {
      const row = object(value);
      const ref = row.$ref;
      if (typeof ref !== "string") return row;
      const [, , kind, name] = ref.split("/");
      if (!name || seen.has(ref) || ref !== "#/components/" + kind + "/" + name) return {};
      const next = kind === "schemas" ? schemas[name] : kind === "responses" ? responses[name] : undefined;
      return resolve(next, seen.add(ref));
    }
    function property(value: unknown, field: string, depth = 0): unknown {
      if (depth > 12) return;
      const schema = resolve(value);
      const direct = object(schema.properties)[field];
      const inherited: unknown[] = Array.isArray(schema.allOf)
        ? schema.allOf.map(v => property(v, field, depth + 1)) : [];
      const choices = [direct, ...inherited].filter(record);
      return choices.length === 1 ? choices[0] : undefined;
    }
    const response = resolve(object(operation.responses)["2XX"]);
    const root = object(object(response.content)["application/json"]).schema;
    for (const t of matching) {
      const p = JSON.parse(t.preconditions);
      if (p.binary || p.taskData || p.workbookHelpers) continue;
      const fields = new Set(Object.keys(JSON.parse(t.projection)));
      for (const key of Object.keys(p.matchArgs ?? {})) fields.add(key.split(".")[0] ?? "");
      if (p.filter) fields.add(p.filter.field);
      if (p.calendarShared !== undefined) for (const key of calendarChecks) fields.add(key);
      if (p.tenantSite) fields.add("sharepointIds");
      if (p.ownNotebook || p.sharedNotebook) fields.add("userRole");
      if (p.sharedNotebook) fields.add("isShared");
      if (p.customContactFolder) fields.add("wellKnownName");
      if (p.ownDrive) fields.add("owner").add("driveType");
      if (p.localItem) fields.add("remoteItem");
      if (p.workbookEvidence) for (const key of workbookFields) fields.add(key);
      if (p.fileEvidence) for (const key of fileChecks) fields.add(key);
      const page = t.paging === "page";
      const schema = page ? resolve(property(root, "value")).items : root;
      const values = new Map<string, string>();
      for (const field of fields) {
        const declaration = property(schema, field);
        // A reference may point at a different object definition across versions.
        // Keep even an identical reference out of the verified scalar set.
        const encoded = JSON.stringify(declaration, stable);
        values.set(field, !encoded ? "missing" : encoded.includes('"$ref"') ? "reference" : encoded);
      }
      if (page) values.set("@paging", JSON.stringify(operation["x-ms-pageable"], stable) ?? "missing");
      entries.set(sourceId + "#" + t.id, values);
    }
  }
  function compare(a: string, b: string, authority: string) {
    const left = entries.get(a + "#" + authority);
    const right = entries.get(b + "#" + authority);
    if (!left || !right) return;
    const changed: string[] = [], missing: string[] = [], referenced: string[] = [];
    for (const [key, value] of left) {
      const other = right.get(key);
      if (!other || value === "missing" || other === "missing") missing.push(key);
      else if (value === "reference" || other === "reference") referenced.push(key);
      else if (other !== value) changed.push(key);
    }
    return { fields: [...left.keys()], changed, missing, referenced };
  }
  return { capture, compare };
}
export type ProjectionIndex = ReturnType<typeof projectionIndex>;
