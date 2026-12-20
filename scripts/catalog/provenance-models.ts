// Keep exact named JSON declarations only. An absent model is never evidence
// that a request is unsupported, or that another navigation is interchangeable.
export type Models = { request?: string; response?: string; collection?: string; target?: string; parent?: string };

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
  function schema(value: unknown) {
    const response = name(value, "responses");
    const body = response ? object(object(components).responses)[response] : value;
    return name(object(object(object(body).content)["application/json"]).schema);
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
      target: response(object(paths[path]).get), parent: response(object(paths[parent]).get) };
  };
}
