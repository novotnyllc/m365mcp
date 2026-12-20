import { z } from "zod";
import { referenceExample, referencePattern } from "./reference-format.ts";
import { GraphError, object, type Operation } from "./mail.ts";

const target = z.string().regex(referencePattern).describe("Temporary message reference.");
const line = z.string().max(255).regex(/^[^\p{Cc}\p{Cs}]*$/u);
const text = z.string().max(16_384).regex(/^(?:[^\p{Cc}\p{Cs}]|[\n\t\r])*$/u);
export const address = z.email().max(254);
const recipients = z.array(address).max(50);
const compose = z.strictObject({
  to: recipients.min(1), cc: recipients.optional(), bcc: recipients.optional(),
  subject: line.min(1), body: text.min(1).describe("Plain text."),
});
// An empty To is an explicit request to save without any recipients.
// Keep the same cross-field restriction in discovery and the right fingerprint.
const draft = compose.extend({
  to: recipients.describe("Use [] for an unsent draft without recipients. Then omit cc and bcc or use [] for each."),
}).refine(({ to, cc, bcc }) => to.length > 0 || (!cc?.length && !bcc?.length)).meta({
  anyOf: [
    { properties: { to: { minItems: 1 } } },
    { properties: { to: { maxItems: 0 }, cc: { maxItems: 0 }, bcc: { maxItems: 0 } } },
  ],
});
const edit = z.strictObject({
  id: target, to: recipients.optional(), cc: recipients.optional(), bcc: recipients.optional(), subject: line.optional(),
  body: z.strictObject({ find: text.min(1), replace: text })
    .describe("Replace one unique literal text span in place. HTML tags and entities cannot be edited.").optional(),
}).refine(args => Object.keys(args).length > 1).describe("Include at least one change. Supplied recipient lists replace that list.");
export type Edit = z.infer<typeof edit>;

const message = { to: ["pat@example.test"], subject: "Meeting", body: "Can we meet on Monday?" };
const composeParams = "to:string[],subject:string,body:string,cc?:string[],bcc?:string[]";

const contracts = [
  { op: "mail.move", topic: "mail.filing", label: { en: "File mail", es: "Mover correo", ja: "メールを移動" },
    description: "Move one message to a folder in your mailbox. Return a temporary reference to the moved message.",
    params: "id:string,destinationId:string", example: { id: referenceExample, destinationId: referenceExample },
    schema: z.strictObject({ id: target, destinationId: z.string().regex(referencePattern).describe("Temporary destination folder reference.") }) },
  { op: "mail.createDraft", topic: "mail.drafts", label: { en: "Create new drafts", es: "Crear borradores", ja: "下書きを新規作成" },
    description: "Save a plain-text draft in Outlook with or without recipients. Send it manually in Outlook.",
    params: composeParams, example: message, schema: draft },
  { op: "mail.createReply", topic: "mail.drafts", label: { en: "Draft replies", es: "Redactar respuestas", ja: "返信の下書きを作成" },
    description: "Create a reply in the original conversation. Send it manually in Outlook.",
    params: "id:string,body:string", example: { id: referenceExample, body: "Thank you!" },
    schema: z.strictObject({ id: target, body: text.min(1) }) },
  { op: "mail.editDraft", topic: "mail.drafts", label: { en: "Edit existing drafts", es: "Editar borradores", ja: "既存の下書きを編集" },
    description: "Edit an unsent draft in place with If-Match. Stale changes were tested for subject edits only. Unsynced saves may overwrite changes.",
    params: "id:string,subject?:string,to?:string[],cc?:string[],bcc?:string[],body?:{find:string,replace:string}",
    example: { id: referenceExample, body: { find: "Dear Pat", replace: "Hi Pat" } }, schema: edit },
  { op: "mail.send", topic: "mail.outbound", label: { en: "Send new message", es: "Enviar mensaje nuevo", ja: "新規メールを送信" },
    description: "Send a new plain-text message. Existing drafts must be sent manually in Outlook.",
    params: composeParams, example: message, schema: compose },
] as const;

export const effectRights = contracts.map(({ op, label, description, schema }) => ({
  id: op, revision: op === "mail.send" ? "1" : op === "mail.move" ? "2" : "3",
  effect: op === "mail.send" ? "send" as const : "write" as const,
  label: label.en, description, scopes: [op === "mail.send" ? "Mail.Send" : "Mail.ReadWrite"],
  limits: z.toJSONSchema(schema, { override: ({ jsonSchema }) => { delete jsonSchema.description; } }),
}));

const result = "{intentId:string,status:string,approvalUrl?:string,id?:string,guidance?:string}";
type EffectOperation = Omit<Operation, "effect" | "js"> & { effect: "send" | "write"; example: Record<string, unknown> };
export const effectOperations: readonly EffectOperation[] = contracts.map(({ op, label, topic, params, schema, example }, index) => {
  const right = effectRights[index];
  if (!right) throw new Error("Missing mail right");
  return { op, label, topic, example, right: op, effect: right.effect, args: z.toJSONSchema(schema), source: "Outlook",
    result, signature: `${op}(${params}) -> ${result}` };
});

function parse<T extends z.ZodType>(schema: T, value: unknown): z.infer<T> {
  const parsed = schema.safeParse(value);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  return parsed.data;
}

export function normalize(op: string, value: unknown) {
  if (!object(value) || new TextEncoder().encode(JSON.stringify(value)).length > 32_768) {
    throw new GraphError("invalid_arguments");
  }
  const [move, , reply] = contracts;
  switch (op) {
    case "mail.move": return { op, args: parse(move.schema, value) } as const;
    case "mail.createReply": return { op, args: parse(reply.schema, value) } as const;
    case "mail.editDraft": return { op, args: parse(edit, value) } as const;
    case "mail.createDraft": return { op, args: parse(draft, value) } as const;
    case "mail.send": return { op, args: parse(compose, value) } as const;
    default: throw new GraphError("unavailable");
  }
}

// This local permission has no standalone operation. Both the selected action
// and removal permission are required for a move to Deleted Items.
export const removalRight = Object.freeze({
  id: "mail.remove", revision: "1", effect: "write", scopes: Object.freeze(["Mail.ReadWrite"]),
  label: "Move mail to Deleted Items",
  description: "Allow a reviewed move to Deleted Items, including when unsubscribing. Never permanently delete mail.",
} as const);
