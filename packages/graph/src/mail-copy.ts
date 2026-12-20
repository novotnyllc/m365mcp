import { createHash } from "node:crypto";
import { z } from "zod";
import { changeResult, effectReceipt, receiptRevision } from "./effect-receipt.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { once, request } from "./mail-action-wire.ts";
import { address } from "./mail-effect-contracts.ts";
import { conversation, GraphError, id, rights } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const op = "mail.copy";
const operationId = "me.messages.message.copy";
const message = "/me/messages/{message-id}";
const folder = "/me/mailFolders/{mailFolder-id}";
const path = message + "/copy";
const revision = "2";
const consumes: Consumes = {
  messageId: { kind: "mail.message", from: ["mail.messages.targets"] },
  destinationId: { kind: "mail.folder", from: ["mail.folders.get"] },
};
const schema = z.strictObject({
  messageId: z.string().regex(referencePattern).describe("Temporary message reference from mail.messages.targets."),
  destinationId: z.string().regex(referencePattern).describe("Temporary destination folder reference from mail.folders.get."),
});
const recipient = z.object({ emailAddress: z.object({ address }) });
const line = z.string().max(1024).regex(/^[^\p{Cc}\p{Cf}\p{Cs}]*$/u);
const source = z.object({
  id: z.string().regex(id), subject: line, changeKey: z.string().regex(conversation),
  parentFolderId: z.string().regex(id), isDraft: z.literal(false), conversationId: z.string().regex(conversation),
  internetMessageId: line.refine(v => Boolean(v.trim())), from: recipient, sender: recipient, hasAttachments: z.boolean(),
});
const location = z.object({
  id: z.string().regex(id), displayName: line.refine(v => Boolean(v.trim())),
  parentFolderId: z.string().regex(id), isHidden: z.literal(false),
});
const bound = 12;
const email = { emailAddress: { address: "string" } };
const reviewFields = { id: "id", subject: "string", changeKey: "string", parentFolderId: "id", isDraft: "boolean",
  conversationId: "string", internetMessageId: "string", from: email, sender: email, hasAttachments: "boolean" };

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function endpoint(template: string, value: string) {
  check(id.test(value));
  return new URL("https://graph.microsoft.com/v1.0" + template.replace(/\{[\w-]+\}/, encodeURIComponent(value)));
}

function helper(name: string, template: typeof message | typeof folder, projection: object, conditions: object) {
  return Object.freeze({
    id: op + "." + name, role: "preflight" as const, consumer: operationId,
    version: "v1.0", method: "GET", target: "me", effect: "read", authority: op, paging: "single",
    path: template, operationId: template === folder ? "me.GetMailFolders" : "me.GetMessages",
    documentation: template === folder ? "mailfolder-get" : "message-get", scope: "Mail.Read",
    projection: JSON.stringify(projection), preconditions: JSON.stringify(conditions),
  });
}

const original = helper("preflight", message, reviewFields, { id: "messageId", isDraft: false });
const root = helper("root", folder, { id: "id" }, { alias: "msgfolderroot" });
const deleted = helper("deleted", folder, { id: "id" }, { alias: "deleteditems" });
const ancestor = helper("ancestor", folder, { id: "id", displayName: "string", parentFolderId: "id", isHidden: "boolean" },
  { bound, isHidden: false, excludeDeletedDestination: true });
const verify = helper("verify", message, reviewFields, { id: "messageId", after: 201, unchanged: true });
const preflights = Object.freeze([original, root, deleted, ancestor, verify]);
const requiresRights = Object.freeze(["mail.read"]);
const label = Object.freeze({ en: "Copy a message to another folder", es: "Copiar un mensaje a otra carpeta",
  ja: "メッセージを別のフォルダーにコピー" });
const guidance = Object.freeze({
  consequence: "Ask Outlook to copy this message and keep the original. The copy may include attachments, inline images and changes made after the last check. Anyone with access to the destination can see the copy. Only message metadata is checked. The body and attachments are not verified.",
  reconcile: "Check both folders in Outlook, including the body, attachments and inline images. Do not repeat the request while uncertain. Another copy could create a duplicate.",
  changed: "Check the message and both folder paths in Outlook and review the copy again.",
});
const args = z.toJSONSchema(schema);
const transport = Object.freeze({
  id: op, version: "v1.0", method: "POST", path, operationId, documentation: "message-copy",
  scope: "Mail.ReadWrite", target: "me", effect: "write" as const, authority: op, role: "change" as const,
  paging: "single", projection: JSON.stringify({ status: "Accepted" }),
  preconditions: JSON.stringify({ revision, args, consumes, requiresRights, body: { destinationId: "destinationId" },
    status: 201, assurance: "returnedCopyMetadataAndSourceVersion", receiptRevision, preflights }),
});
const limits = digest([1, transport, guidance, label.en]);
const right = Object.freeze({ id: op, revision, effect: transport.effect, label: label.en,
  description: "Request a copy of one non-draft message in another visible folder in your mailbox. Attachments and inline images may be copied. Only metadata is checked.",
  scopes: Object.freeze([transport.scope]), limits, requiresRights });
const operation = Object.freeze({ op, right: op, effect: transport.effect, topic: "mail.messages", source: "Outlook",
  label, terms: "copy duplicate folder message copiar carpeta mensaje フォルダー コピー メッセージ", args,
  example: Object.freeze({ messageId: referenceExample, destinationId: referenceExample }), result: changeResult,
  signature: op + "(messageId:string,destinationId:string) -> " + changeResult });

export function compileMailCopy() {
  return Object.freeze({ operation, right, transport, preflights, guidance, plan, requiresRights, requiresProof: true });
}

type Inspect = (read: typeof original, value: string) => Promise<Record<string, unknown>>;

async function folderPaths(inspect: Inspect, from: string, to: string) {
  const rootId = (await inspect(root, "msgfolderroot")).id;
  const deletedId = (await inspect(deleted, "deleteditems")).id;
  check(rootId !== deletedId && from !== to);
  const seen = new Map<string, z.infer<typeof location>>();
  async function walk(start: string) {
    const ids: string[] = [];
    const names: string[] = [];
    for (let cursor = start; cursor !== rootId;) {
      check(!ids.includes(cursor));
      let item = seen.get(cursor);
      if (!item) {
        check(seen.size < bound);
        const parsed = location.safeParse(await inspect(ancestor, cursor));
        check(parsed.success);
        item = parsed.data;
        seen.set(cursor, item);
      }
      ids.unshift(cursor);
      names.unshift(JSON.stringify(item.displayName));
      cursor = item.parentFolderId;
    }
    check(names.length);
    return { ids, label: names.join(" / ") };
  }
  const source = await walk(from);
  const destination = await walk(to);
  check(source.label !== destination.label && !destination.ids.some(value => value === deletedId));
  return { from: source.label, to: destination.label, evidence: digest([rootId, deletedId, source, destination]) };
}

function single(data: Record<string, unknown>) {
  check(typeof data.id === "string" && id.test(data.id) &&
    !Object.keys(data).some(name => name.endsWith("@odata.nextLink") || name.endsWith("@odata.deltaLink")));
  return data;
}

function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
  const actor = digest([grant.identity.tid, grant.identity.oid]);
  function authorize() {
    grant.recheck();
    check(grant.identity.tid && grant.identity.oid && actor === digest([grant.identity.tid, grant.identity.oid]));
    for (const expected of [right, ...rights]) {
      const matches = grant.rights.filter(r => r.id === expected.id);
      const current = matches[0];
      check(matches.length === 1 && current && current.revision === expected.revision &&
        current.effect === expected.effect && current.scopes.length === 1 && current.scopes[0] === expected.scopes[0] &&
        current.limits === ("limits" in expected ? expected.limits : undefined));
    }
  }
  authorize();
  const parsed = schema.safeParse(input);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  const refs = parsed.data;
  let prepared = false;
  let reviewing = false;
  let state: { json: string; url: URL; body: string; recheck(): void; verify(data: Record<string, unknown>): Promise<void> } | undefined;

  async function review(): Promise<EffectReview> {
    check(!prepared && !reviewing);
    state = undefined;
    reviewing = true;
    try {
      authorize();
      const proof = await reader.resolveChange(grant, consumes, refs);
      function recheck() { authorize(); proof.recheck(); }
      const { messageId, destinationId } = proof.args;
      check(typeof messageId === "string" && id.test(messageId) && typeof destinationId === "string" && id.test(destinationId));
      const inspect: Inspect = async (read, value) => {
        const url = endpoint(read.path, value);
        url.searchParams.set("$select", Object.keys(JSON.parse(read.projection)).join(","));
        recheck();
        const data = await grant.dispatch(op, bearer => {
          recheck();
          const controller = new AbortController();
          const wire = request(url, bearer, controller, "GET");
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            const response = await once(wire, throttle);
            check(!response.url || response.url === wire.url);
            return single(await graphObject(response, 200));
          });
        });
        recheck();
        check(read === root || read === deleted || data.id === value);
        return data;
      };
      const current = source.safeParse(await inspect(original, messageId));
      check(current.success);
      const data = current.data;
      const paths = await folderPaths(inspect, data.parentFolderId, destinationId);
      const body = JSON.stringify({ destinationId });
      const approved = {
        title: label.en, target: digest("/me/messages/" + encodeURIComponent(messageId)), expiresAt: proof.expiresAt,
        fields: [
          { label: "Current subject", value: JSON.stringify(data.subject) },
          { label: "Original sender", value: data.sender.emailAddress.address },
          { label: "Original FROM", value: data.from.emailAddress.address },
          { label: "Source folder", value: paths.from },
          { label: "Destination folder", value: paths.to },
          { label: "Attachment indicator", value: data.hasAttachments ?
            "Outlook reports non-inline attachments. Inline images are not checked." :
            "Outlook reports no non-inline attachments. Inline images may still be present." },
          { label: "Message version fingerprint", value: digest(data).slice(0, 12) },
        ],
        preconditions: { actor, source: digest(data), folders: paths.evidence, payload: digest(body) },
      };
      recheck();
      state = {
        json: JSON.stringify(approved), body, url: endpoint(path, messageId), recheck,
        async verify(row) {
          const result = source.safeParse(single(row));
          check(result.success && result.data.id !== messageId && result.data.parentFolderId === destinationId &&
            result.data.changeKey !== data.changeKey && digest(result.data) === digest({
              ...data, id: result.data.id, parentFolderId: destinationId, changeKey: result.data.changeKey,
            }));
          // A copy must leave the reviewed source in place. Never repeat a POST
          // when the copy or the independent source read cannot be corroborated.
          const after = source.safeParse(await inspect(verify, messageId));
          check(after.success && digest(after.data) === digest(data));
          recheck();
        },
      };
      return approved;
    } finally {
      reviewing = false;
    }
  }

  function prepare(approved: EffectReview, bearer: string) {
    const step = state;
    state = undefined;
    check(!prepared && step && step.json === JSON.stringify(approved));
    prepared = true;
    step.recheck();
    const controller = new AbortController();
    const wire = request(step.url, bearer, controller, "POST", step.body);
    return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
      step.recheck();
      try {
        const response = await once(wire, throttle);
        const receipt = await effectReceipt(response, wire.url, 201);
        if (receipt) return receipt;
        await step.verify(await graphObject(response, 201));
        // A 201 and matching fields corroborate a new item, not the body,
        // attachment contents or inline images. Never issue a content receipt.
        return { status: "Accepted" };
      } catch {
        return { status: "Unknown" };
      }
    });
  }
  return { right: op, args: structuredClone(refs), lock: digest([path, refs]), transportRevision: limits, review, prepare };
}
