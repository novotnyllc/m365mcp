import { createHash } from "node:crypto";
import { z } from "zod";
import { boundedText } from "@m365mcp/broker/src/body.ts";
import { sentMessage, unsubscribeMessage } from "./mail-action-review.ts";
import { effectRights, removalRight } from "./mail-effect-contracts.ts";
import type { EffectPlan, EffectReview, EffectOutcome } from "./effects.ts";
import { GraphError, id, rights } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const recall = "mail.recall";
const unsubscribe = "mail.unsubscribe";
const bulk = "mail.folders.markRead";
export type MailActionSpec = { mailAction: typeof recall | typeof unsubscribe | typeof bulk };

const version = "beta";
const method = "POST";
const revision = "2";
const folderPath = "/me/mailFolders/{mailFolder-id}";
const messagePath = "/me/messages/{message-id}";
const descriptors = {
  [recall]: {
    path: "/me/mailFolders/sentitems/messages/{message-id}/recall",
    operationId: "beta:api/message-recall.md#POST /me/mailFolders/sentitems/messages/{}/recall",
    documentation: "message-recall", target: "me", effect: "write", scope: "Mail.ReadWrite", requiresRights: ["mail.read"],
    label: { en: "Request message recall", es: "Solicitar la recuperación del mensaje", ja: "送信済みメッセージの取り消しを依頼" },
    terms: "recall sent recuperar enviados 送信済み 取り消し",
    description: "Request recall of one original message in your Sent Items folder.",
    guidance: {
      consequence: "Request recall from the recipients shown. They may be notified and may still have access to the message.",
      reconcile: "Check the recall report in Outlook before making another request.",
      changed: "Check the original message in Sent Items and review the recipients again.",
    },
  },
  [unsubscribe]: {
    path: "/users/{user-id}/messages/{message-id}/unsubscribe",
    operationId: "users.user.messages.message.unsubscribe", documentation: "message-unsubscribe",
    target: "users", effect: "send", scope: "Mail.Send", requiresRights: ["mail.read", "mail.send", "mail.remove"],
    label: { en: "Unsubscribe and move to Deleted Items", es: "Cancelar suscripción y mover a Elementos eliminados",
      ja: "配信停止を依頼して削除済みアイテムに移動" },
    terms: "unsubscribe newsletter cancelar suscripción boletín 配信停止 購読解除",
    description: "Email the reviewed unsubscribe command and move this message to Deleted Items.",
    guidance: {
      consequence: "Send the unsubscribe email from your account and move this message to Deleted Items. The sender controls future delivery.",
      reconcile: "Check Sent Items and Deleted Items in Outlook and confirm subscription status with the sender before another request.",
      changed: "Review the current message, email destination and unsubscribe command again.",
    },
  },
  [bulk]: {
    path: folderPath + "/updateAllMessagesReadState", operationId: "me.mailFolders.mailFolder.updateAllMessagesReadState",
    documentation: "mailfolder-updateallmessagesreadstate", target: "me", effect: "write", scope: "Mail.ReadWrite", requiresRights: [],
    label: { en: "Mark a folder read", es: "Marcar una carpeta como leída", ja: "フォルダー内をすべて既読にする" },
    terms: "mark all read marcar todo leído すべて既読 フォルダー",
    description: "Mark all messages in one folder read and suppress read receipts.",
    guidance: {
      consequence: "Mark every message in the folder at processing time as read, including new arrivals. Suppress read receipts.",
      reconcile: "Check the folder and the operation status in Outlook before another request.",
      changed: "Check the current folder and counts in Outlook and review this bulk change again.",
    },
  },
} as const;

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

const address = { emailAddress: { address: "string" } };
const source = { id: "id", changeKey: "string", parentFolderId: "id", subject: "string", isDraft: "boolean",
  sender: address, from: address, internetMessageId: "string", sentDateTime: "string" };
const folder = { id: "id", displayName: "string", wellKnownName: { nullable: "string" } };

export function compileMailAction(spec: MailActionSpec) {
  const op = spec.mailAction;
  check(Object.keys(spec).length === 1 && Object.hasOwn(descriptors, op));
  const descriptor = descriptors[op];
  const { operationId, target, effect, path, scope, documentation, description, terms } = descriptor;
  const label = Object.freeze(descriptor.label);
  const guidance = Object.freeze(descriptor.guidance);
  const requiresRights = Object.freeze(descriptor.requiresRights);
  const key = op === bulk ? "folderId" : "messageId";
  const consumes: Consumes = op === bulk ? {
    folderId: { kind: "mail.folder", from: ["mail.folders.targets", "mail.folders.childTargets"], global: true as const },
  } : { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } };
  const reference = z.string().regex(referencePattern);
  const schema = z.strictObject({ [key]: reference.describe("Temporary reference from " + Object.values(consumes)[0]?.from.join(" or ")) });
  const args = z.toJSONSchema(schema);
  const body = op === bulk ? { isRead: true, suppressReadReceipts: true } : null;
  function preflight(isFolder: boolean, projection: object) {
    return Object.freeze({
      id: op + (isFolder && op === recall ? ".folder" : ".preflight"), role: "preflight" as const, consumer: operationId,
      version, method: "GET", target: "me", effect: "read", authority: op, paging: "single",
      path: isFolder ? folderPath : messagePath, operationId: isFolder ? "me.GetMailFolders" : "me.GetMessages",
      documentation: isFolder ? "mailfolder-get" : "message-get", scope: isFolder ? "Mail.ReadWrite" : "Mail.Read",
      projection: JSON.stringify(projection), preconditions: JSON.stringify({ id: isFolder && op === recall ? "parentFolderId" : key }),
    });
  }
  const preflights = Object.freeze(op === bulk ? [
    preflight(true, { ...folder, unreadItemCount: "number", totalItemCount: "number", isHidden: "boolean" }),
  ] : op === recall ? [
    preflight(false, { ...source, toRecipients: [address], ccRecipients: [address], bccRecipients: [address] }),
    preflight(true, folder),
  ] : [
    preflight(false, { ...source, unsubscribeEnabled: "boolean", unsubscribeData: ["string"],
      internetMessageHeaders: [{ name: "string", value: "string" }] }),
  ]);
  const transport = Object.freeze({
    id: op, version, method, path, operationId, documentation, scope, target, effect, authority: op, role: "change" as const,
    paging: "single", projection: JSON.stringify({ status: "Accepted" }),
    preconditions: JSON.stringify({ revision, args, consumes, requiresRights, ownOid: op === unsubscribe, body, status: 202, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const requiresAny = Object.freeze([Object.freeze(Object.values(consumes).flatMap(rule => rule.from))]);
  const right = Object.freeze({ id: op, revision, effect, label: label.en, description, scopes: Object.freeze([scope]), limits,
    ...(requiresRights.length && { requiresRights }), requiresAny });
  const result = "{intentId:string,status:string,approvalUrl?:string,id?:string,guidance?:string}";
  const operation = Object.freeze({ op, right: op, effect, topic: op === bulk ? "mail.folders" : "mail.messages",
    source: "Outlook", label, terms, example: Object.freeze({ [key]: referenceExample }), args, result,
    signature: op + "(" + key + ":string) -> " + result });
  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    // The published folder contract conflicts with a removal marker in the
    // pinned metadata. No proposal or dispatch until this is resolved.
    if (op === bulk) throw new GraphError("unavailable");
    const { tid, oid } = grant.identity;
    const actor = digest([tid, oid]);
    const dependencies = requiresRights.map(name => {
      const expected = [...rights, ...effectRights, removalRight].find(r => r.id === name);
      check(expected);
      return expected;
    });
    function authorize() {
      grant.recheck();
      check(mailbox.test(tid) && mailbox.test(oid) && tid === grant.identity.tid && oid === grant.identity.oid);
      for (const expected of [right, ...dependencies]) {
        check(grant.rights.some(r => r.id === expected.id && r.revision === expected.revision &&
          r.effect === expected.effect && r.scopes.length === 1 && r.scopes[0] === expected.scopes[0] &&
          JSON.stringify(r.limits) === JSON.stringify("limits" in expected ? expected.limits : undefined)));
      }
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const refs = parsed.data;
    let prepared = false;
    let state: { json: string; url: URL; recheck(): void } | undefined;
    async function review(): Promise<EffectReview> {
      check(!prepared);
      state = undefined;
      authorize();
      const proof = await reader.resolveChange(grant, consumes, refs);
      function recheck() { authorize(); proof.recheck(); }
      async function inspect(index: number, value: string) {
        const read = preflights[index];
        check(read && id.test(value));
        const url = endpoint(read.path, value);
        url.searchParams.set("$select", Object.keys(JSON.parse(read.projection)).join(","));
        recheck();
        const row = await grant.dispatch(op, bearer => {
          recheck();
          const controller = new AbortController();
          const wire = request(url, bearer, controller, "GET");
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            return graphObject(await once(wire, throttle), 200);
          });
        });
        recheck();
        check(row.id === value && !Object.keys(row).some(name => name.endsWith("@odata.nextLink")));
        return row;
      }
      const value = proof.args[key];
      check(typeof value === "string" && id.test(value));
      const data = await inspect(0, value);
      const preview = op === recall ? sentMessage(data) : unsubscribeMessage(data);
      if (op === recall) {
        check("parent" in preview && typeof preview.parent === "string");
        const folder = await inspect(1, preview.parent);
        check(folder.wellKnownName === "sentitems" && typeof folder.displayName === "string" &&
          folder.displayName.trim() && folder.displayName.isWellFormed());
        preview.fields.push({ label: "Current displayName", value: JSON.stringify(folder.displayName) });
      }
      const approved = {
        title: label.en, target: digest("/me/messages/" + encodeURIComponent(value)), expiresAt: proof.expiresAt,
        fields: preview.fields, preconditions: { actor, changeKey: preview.changeKey, version, operationId },
      };
      recheck();
      state = { json: JSON.stringify(approved), url: endpoint(path.replace("{user-id}", oid), value), recheck };
      return approved;
    }
    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      check(!prepared && step && step.json === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      const wire = request(step.url, bearer, controller, "POST");
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const response = await once(wire, throttle);
          if (response.status === 202 && !response.redirected) {
            // Recall can return server details. Never expose or act on them.
            if (op === recall) {
              void response.body?.cancel().catch(() => {});
              return { status: "Accepted" };
            }
            if (!response.body || await boundedText(response, 1) === "") return { status: "Accepted" };
          } else {
            void response.body?.cancel().catch(() => {});
            if (!response.redirected) {
              if ([404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
              if ([400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
            }
          }
        } catch {
          // No fallback or replay of a possibly accepted action.
        }
        return { status: "Unknown" };
      });
    }
    return { right: op, args: structuredClone(refs), lock: digest([path, refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresRights, requiresProof: true });
}

const mailbox = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

function endpoint(path: string, value: string) {
  return new URL("https://graph.microsoft.com/beta" + path.replace(/\{[\w-]+\}/, encodeURIComponent(value)));
}

function request(url: URL, bearer: string, controller: AbortController, method: "GET" | "POST") {
  return new Request(url, { method, headers: { Authorization: "Bearer " + bearer, Accept: "application/json" },
    redirect: "manual", signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

async function once(request: Request, throttle: (wait: number) => void) {
  try {
    const response = await fetch(request);
    if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
    return response;
  } catch {
    throw new GraphError("provider_error");
  }
}
