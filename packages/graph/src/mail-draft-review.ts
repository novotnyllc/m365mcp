import { z } from "zod";
import { address } from "./mail-effect-contracts.ts";
import { conversation, GraphError, id } from "./mail.ts";
import { referencePattern } from "./reference-format.ts";

export type DraftOp = "mail.createReplyAll" | "mail.createForward";
const plain = z.string().max(16_384).regex(/^(?:[^\p{Cc}\p{Cf}\p{Cs}]|\r?\n|\t)*$/u);
const line = z.string().max(255).regex(/^[^\p{Cc}\p{Cf}\p{Cs}]*$/u);
const targets = z.array(address).max(50);
const draftInput = z.strictObject({
  id: z.string().regex(referencePattern).describe("Temporary message reference from a mailbox read."),
  body: plain.min(1).describe("Plain text to place before the complete quoted message."),
  to: targets.min(1).describe("Every intended To address, in order."),
  cc: targets.describe("Every intended Cc address, in order. Use [] to forward."),
});
export function draftSchema(op: DraftOp) {
  return op === "mail.createReplyAll" ? draftInput :
    draftInput.extend({ cc: z.array(address).max(0).describe("Use [] to forward without Cc.") });
}
const person = z.object({ emailAddress: z.object({ address }) }).transform(v => v.emailAddress.address);
const recipients = z.array(person).max(50);
const text = z.object({ contentType: z.enum(["Text", "text"]), content: plain });
const message = z.object({
  id: z.string().regex(id), parentFolderId: z.string().regex(id), changeKey: z.string().regex(conversation),
  conversationId: z.string().regex(conversation), isDraft: z.boolean(), subject: line,
  body: text, from: person, sender: person, replyTo: recipients, toRecipients: recipients, ccRecipients: recipients,
  bccRecipients: z.array(person).max(0), hasAttachments: z.literal(false),
});
const original = message.extend({ isDraft: z.literal(false), internetMessageId: line.min(1) });
const item = (value: string) => ({ emailAddress: { address: value } });

export function requireDraft(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function unambiguous(data: Record<string, unknown>) {
  requireDraft((!Object.hasOwn(data, "@odata.type") || data["@odata.type"] === "#microsoft.graph.message") &&
    (!Object.hasOwn(data, "attachments") || Array.isArray(data.attachments) && !data.attachments.length) &&
    !Object.keys(data).some(k => k.endsWith("@odata.nextLink") || k.endsWith("@odata.deltaLink")));
}

function unique(values: string[]) {
  return new Set(values.map(v => v.toLowerCase())).size === values.length;
}

export function draftArgs(op: DraftOp, input: unknown) {
  const result = draftSchema(op).safeParse(input);
  if (!result.success || !result.data.body.trim() || !unique([...result.data.to, ...result.data.cc])) throw new GraphError("invalid_arguments");
  return result.data;
}

function exact(a: unknown, b: unknown) { return JSON.stringify(a) === JSON.stringify(b); }

export function draftContent(op: DraftOp, args: ReturnType<typeof draftArgs>, raw: Record<string, unknown>, self: string) {
  unambiguous(raw);
  const parsed = original.safeParse(raw);
  requireDraft(parsed.success);
  const data = parsed.data;
  const { from, sender, replyTo, toRecipients: to, ccRecipients: cc } = data;
  const reply = op === "mail.createReplyAll";
  requireDraft(data.internetMessageId.trim() && data.body.content.trim() && from === sender && replyTo.length <= 1);
  if (reply) {
    // Only remove a literal match to the authenticated mailbox. Never infer
    // aliases, expand a list, merge duplicate recipients or expose hidden Bcc.
    const direct = replyTo[0] ?? from;
    const visible = [...to, ...cc];
    requireDraft(visible.includes(self) && unique([direct, ...visible]) && from.toLowerCase() !== self.toLowerCase());
    const others = (value: string) => value !== self;
    requireDraft(exact(args.to, [direct, ...to.filter(others)]) && exact(args.cc, cc.filter(others)));
  }
  const subject = (reply ? "RE: " : "FW: ") + data.subject;
  // Supply the entire body instead of a comment that asks Outlook to generate
  // a quote. Newlines in the new plain-text message are explicitly CRLF.
  const quote = data.body.content.split(/\r?\n/).map(part => "> " + part).join("\r\n");
  const content = args.body.replace(/\r?\n/g, "\r\n") + "\r\n\r\n" + quote;
  requireDraft(line.safeParse(subject).success && plain.safeParse(content).success);
  const body = { contentType: "Text", content };
  const payload = JSON.stringify({ message: {
    subject, body, toRecipients: args.to.map(item), ccRecipients: args.cc.map(item), bccRecipients: [],
  } });
  const fields = [
    { label: "Original sender", value: sender }, { label: "Original FROM", value: from },
    { label: "Original Reply-To", value: replyTo.join(", ") || "(none)" },
    { label: "Original TO", value: to.join(", ") || "(none)" }, { label: "Original CC", value: cc.join(", ") || "(none)" },
    { label: "Current subject", value: JSON.stringify(data.subject) }, { label: "Draft sender", value: self },
    { label: "Resulting TO", value: args.to.join(", ") }, { label: "Resulting CC", value: args.cc.join(", ") || "(none)" },
    { label: "Resulting BCC", value: "(none)" }, { label: "New subject", value: JSON.stringify(subject) },
    { label: "Full draft including quote", value: content },
  ];
  function verify(row: Record<string, unknown>, drafts: string) {
    unambiguous(row);
    const result = message.safeParse(row);
    requireDraft(result.success);
    const after = result.data;
    requireDraft(after.id !== data.id && after.changeKey !== data.changeKey && after.isDraft &&
      after.conversationId === data.conversationId && after.parentFolderId === drafts &&
      after.subject === subject && after.body.content === content && after.from === self && after.sender === self &&
      after.replyTo.length === 0 && exact(after.toRecipients, args.to) && exact(after.ccRecipients, args.cc));
    return after;
  }
  return { data, fields, payload, verify };
}
