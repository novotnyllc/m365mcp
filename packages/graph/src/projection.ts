import { z } from "zod";
import { GraphError, id, object } from "./mail.ts";

const leaves = {
  id: z.string().regex(id),
  string: z.string().max(4096).refine(value => value.isWellFormed()),
  number: z.number(),
  boolean: z.boolean(),
};
type Field = keyof typeof leaves | Fields | readonly [Field] | { readonly nullable: Field };
export interface Fields { readonly [name: string]: Field }

export function fieldName(key: string) {
  return /^[a-zA-Z][a-zA-Z0-9_]*$/.test(key) && !Object.hasOwn(Object.prototype, key) && key !== "prototype";
}

type Column = { schema: z.ZodType; type: string };
function column(field: Field, depth: number): Column {
  if (depth > 6) throw new Error("Projection too deep");
  if (typeof field === "string") {
    if (!Object.hasOwn(leaves, field)) throw new Error("Unknown projection type");
    return { schema: leaves[field], type: field === "id" ? "string" : field };
  }
  if (Array.isArray(field)) {
    if (field.length !== 1) throw new Error("Expected one projected element type");
    const item = column(field[0], depth + 1);
    return { schema: z.array(item.schema).max(100), type: `Array<${item.type}>` };
  }
  if (!object(field)) throw new Error("Invalid projection");
  if ("nullable" in field) {
    if (Object.keys(field).length !== 1) throw new Error("Invalid nullable field");
    const item = column(field.nullable, depth + 1);
    return { schema: item.schema.nullable(), type: item.type + "|null" };
  }
  return columns(field, depth);
}

function columns(fields: Fields, depth: number) {
  const shape: Record<string, z.ZodType> = {};
  const types: string[] = [];
  if (!object(fields) || !Object.keys(fields).length) throw new Error("Empty projection");
  for (const [key, field] of Object.entries(fields)) {
    if (!fieldName(key) || key === "nullable") throw new Error("Invalid projection field");
    const { schema, type } = column(field, depth + 1);
    shape[key] = schema;
    types.push(`${key}:${type}`);
  }
  // z.object strips undeclared properties at every depth, including objects in arrays.
  return { schema: z.object(shape), type: `{${types.join(",")}}` };
}

export function projection(fields: Fields) {
  const { schema, type } = columns(fields, 0);
  return {
    type,
    select: Object.keys(fields).join(","),
    project(value: unknown): Record<string, unknown> {
      const parsed = schema.safeParse(value);
      if (!parsed.success) throw new GraphError("provider_error");
      return parsed.data;
    },
  };
}
