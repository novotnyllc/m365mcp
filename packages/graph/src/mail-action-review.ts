import { z } from "zod";
import { GraphError, id } from "./mail.ts";
import { address } from "./mail-effect-contracts.ts";

function verify(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

const recipient = z.object({ emailAddress: z.object({ address }) });
const addresses = z.array(recipient).max(500).transform(list => list.map(item => item.emailAddress.address));
const line = z.string().max(1024).regex(/^[^\p{Cc}\p{Cs}]*$/u);
const message = z.object({
  id: z.string().regex(id), isDraft: z.literal(false), changeKey: z.string().regex(/^[A-Za-z0-9+/_-]{1,512}={0,2}$/),
  parentFolderId: z.string().regex(id), subject: line,
  internetMessageId: line.min(1), sentDateTime: z.iso.datetime({ offset: true }),
  from: recipient, sender: recipient,
});
const sent = message.extend({ toRecipients: addresses, ccRecipients: addresses, bccRecipients: addresses });
const newsletter = message.extend({
  unsubscribeEnabled: z.literal(true), unsubscribeData: z.array(z.string().max(1024)).length(1),
  internetMessageHeaders: z.array(z.object({ name: z.string().regex(/^[!-9;-~]{1,128}$/), value: z.string() })).max(512),
});

function sourceFields(data: z.infer<typeof message>) {
  return [
    { label: "messageId", value: data.id }, { label: "folderId", value: data.parentFolderId },
    { label: "Current subject", value: JSON.stringify(data.subject) },
    { label: "Original sender", value: data.sender.emailAddress.address },
    { label: "Original FROM", value: data.from.emailAddress.address },
    { label: "Sent time", value: data.sentDateTime },
    { label: "Internet message ID", value: data.internetMessageId },
  ];
}

export function sentMessage(raw: unknown) {
  const parsed = sent.safeParse(raw);
  verify(parsed.success);
  const data = parsed.data;
  const count = data.toRecipients.length + data.ccRecipients.length + data.bccRecipients.length;
  verify(count > 0 && count <= 500 && data.sender.emailAddress.address === data.from.emailAddress.address);
  return {
    parent: data.parentFolderId, changeKey: data.changeKey,
    fields: [...sourceFields(data),
      { label: "Original TO", value: data.toRecipients.join(", ") || "(none)" },
      { label: "Original CC", value: data.ccRecipients.join(", ") || "(none)" },
      { label: "Original BCC", value: data.bccRecipients.join(", ") || "(none)" }],
  };
}

// Accept only one visible, literal mailbox and optional subject/body commands.
// No URL processing, encoded headers, multiple choices or duplicate fields.
// Compare against the raw header too, since Graph may have discarded alternatives.
export function unsubscribeMessage(raw: unknown) {
  const parsed = newsletter.safeParse(raw);
  verify(parsed.success);
  const data = parsed.data;
  const headers = data.internetMessageHeaders.filter(header => header.name.toLowerCase() === "list-unsubscribe");
  const command = data.unsubscribeData[0];
  const original = headers[0]?.value;
  verify(headers.length === 1 && original && command && original === "<" + command + ">");
  const parts = /^mailto:([A-Za-z0-9_.+-]+@[A-Za-z0-9.-]+)(?:\?([^?]+))?$/.exec(command);
  const destination = parts?.[1];
  verify(destination && address.safeParse(destination).success);
  const used = new Set<string>();
  for (const field of parts?.[2]?.split("&") ?? []) {
    const name = /^(subject|body)=(?:[A-Za-z0-9_.~-]|%20)+$/.exec(field)?.[1];
    verify(name && !used.has(name));
    used.add(name);
  }
  return {
    changeKey: data.changeKey,
    fields: [...sourceFields(data),
      { label: "Unsubscribe destination", value: destination },
      { label: "Unsubscribe command", value: command }],
  };
}
