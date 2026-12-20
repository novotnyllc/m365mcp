import { z } from "zod";
import { GraphError, id, object } from "./mail.ts";

const guid = "[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}";
export const identifiers = {
  id: z.string().regex(id),
  guid: z.guid(),
  versionId: z.string().regex(/^\d{1,10}\.\d{1,10}$/),
  siteOperationId: z.string().regex(/^(?:contentTypeCopy,0x[\da-fA-F]{2,480}|[A-Za-z0-9_-]{1,256})$/),
  listItemId: z.string().regex(/^[1-9]\d{0,9}$/),
  siteId: z.string().regex(new RegExp(
    `^[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?[.]sharepoint[.]com,${guid},${guid}$`)),
  bracedGuid: z.string().regex(new RegExp(`^[{]${guid}[}]$`)),
  driveId: z.string().regex(/^b![A-Za-z0-9_-]{1,512}$/),
  driveItemId: z.string().regex(/^[A-Za-z0-9_-]{1,256}(?:![A-Za-z0-9_-]{1,128})?$/),
  teamsChatId: z.string().regex(new RegExp(
    `^19:(?:[A-Za-z0-9_-]{1,256}@thread[.]v2|${guid}_${guid}@unq[.]gbl[.]spaces)$`)),
  teamsChannelId: z.string().regex(/^19:[A-Za-z0-9_-]{1,256}@thread\.(?:tacv2|skype)$/),
  virtualEventId: z.string().regex(new RegExp(`^${guid}@${guid}$`)),
};
export function identifier(type: unknown): type is keyof typeof identifiers {
  return typeof type === "string" && Object.hasOwn(identifiers, type);
}

const leaves = {
  ...identifiers,
  string: z.string().max(4096).refine(value => value.isWellFormed()),
  number: z.number(),
  boolean: z.boolean(),
};
type Field = "cell" | keyof typeof leaves | Fields | readonly [Field] | { readonly nullable: Field };
export interface Fields { readonly [name: string]: Field | { readonly optional: Field } }

export function fieldName(key: string) {
  return /^[a-zA-Z][a-zA-Z0-9_]*$/.test(key) && !Object.hasOwn(Object.prototype, key) && key !== "prototype";
}

type Column = { schema: z.ZodType; type: string };
function column(field: Field, depth: number, cells: boolean): Column {
  if (depth > 6) throw new Error("Projection too deep");
  if (typeof field === "string") {
    if (field === "cell") {
      if (!cells) throw new Error("Cell outside workbook selection");
      return { schema: z.union([leaves.string, leaves.number, leaves.boolean, z.null()]), type: "string|number|boolean|null" };
    }
    if (!Object.hasOwn(leaves, field)) throw new Error("Unknown projection type");
    return { schema: leaves[field], type: identifier(field) ? "string" : field };
  }
  if (Array.isArray(field)) {
    if (field.length !== 1) throw new Error("Expected one projected element type");
    const item = column(field[0], depth + 1, cells);
    return { schema: z.array(item.schema).max(100), type: `Array<${item.type}>` };
  }
  if (!object(field)) throw new Error("Invalid projection");
  if ("nullable" in field) {
    if (Object.keys(field).length !== 1) throw new Error("Invalid nullable field");
    const item = column(field.nullable, depth + 1, cells);
    return { schema: item.schema.nullable(), type: item.type + "|null" };
  }
  return columns(field, depth);
}

function columns(fields: Fields, depth: number, stringLimit = 4096, cells = false) {
  const shape: Record<string, z.ZodType> = {};
  const types: string[] = [];
  if (!object(fields) || !Object.keys(fields).length) throw new Error("Empty projection");
  for (const [key, field] of Object.entries(fields)) {
    if (!fieldName(key) || (depth > 0 && key === "id") || key === "nullable" || key === "optional") throw new Error("Invalid projection field");
    const optional = object(field) && "optional" in field;
    if (optional && Object.keys(field).length !== 1) throw new Error("Invalid optional field");
    const { schema, type } = column(optional ? field.optional : field, depth + 1, cells);
    shape[key] = field === "string" && stringLimit !== 4096 ? z.string().max(stringLimit).refine(value => value.isWellFormed()) :
      optional ? schema.optional() : schema;
    types.push(`${key}${optional ? "?" : ""}:${type}`);
  }
  // z.object strips undeclared properties at every depth, including objects in arrays.
  return { schema: z.object(shape), type: `{${types.join(",")}}` };
}

export function projection(fields: Fields, stringLimit = 4096, cells = false) {
  const { schema, type } = columns(fields, 0, stringLimit, cells);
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
