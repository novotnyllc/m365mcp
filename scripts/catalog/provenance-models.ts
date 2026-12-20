// Keep exact named JSON declarations only. An absent model is never evidence
// that a request is unsupported, or that another navigation is interchangeable.
export type Models = { request?: string; response?: string; collection?: string; target?: string; parent?: string; propertyOwner?: string };

function object(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" && !Array.isArray(value) ? value as Record<string, unknown> : {};
}

export function modelIndex(paths: Record<string, unknown>, components: unknown) {
  const schemas = object(object(components).schemas);
  function name(value: unknown, kind = "schemas") {
    const ref = object(value).$ref;
    const prefix = "#/components/" + kind + "/";
    if (typeof ref !== "string" || !ref.startsWith(prefix)) return;
    const key = ref.slice(prefix.length);
    if (/^[\w.-]+$/.test(key) && Object.hasOwn(object(object(components)[kind]), key)) return key;
  }
  function jsonSchema(value: unknown) {
    const response = name(value, "responses");
    const body = response ? object(object(components).responses)[response] : value;
    return object(object(object(body).content)["application/json"]).schema;
  }
  function schema(value: unknown) {
    return name(jsonSchema(value));
  }
  function propertyOwner(path: string, parent: string) {
    const property = path.slice(parent.length + 1);
    const type = "microsoft.graph.workbookRange";
    if ((property !== "format" && property !== "sort") ||
      object(paths[path]).description !== "Provides operations to manage the " + property + " property of the " + type + " entity.") return;
    const op = object(object(paths[parent]).get);
    const row = object(jsonSchema(object(op.responses)["2XX"]));
    const pair = row.anyOf;
    if (Object.keys(row).length === 1 && Array.isArray(pair) && pair.length === 2 &&
      Object.keys(object(pair[0])).length === 1 && name(pair[0]) === type &&
      Object.keys(object(pair[1])).length === 2 && pair[1]?.type === "object" && pair[1]?.nullable === true) return type;
  }
  function response(op: unknown) {
    return schema(object(object(op).responses)["2XX"]);
  }
  function collection(key: string) {
    const row = object(schemas[key]);
    const fields = [row, ...(Array.isArray(row.allOf) ? row.allOf : [])]
      .map(part => object(object(part).properties).value).filter(value => value !== undefined);
    const field = object(fields[0]);
    if (fields.length === 1 && field.type === "array") return name(field.items);
  }
  return (path: string, op: Record<string, unknown>): Models => {
    const relation = path.replace(/\/\{[\w-]+\}$/, "");
    const parent = relation.slice(0, relation.lastIndexOf("/"));
    const key = response(op);
    return { request: schema(op.requestBody), response: key, collection: key && collection(key),
      target: response(object(paths[path]).get), parent: response(object(paths[parent]).get), propertyOwner: propertyOwner(path, parent) };
  };
}
