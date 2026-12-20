import { createHash } from "node:crypto";
import { z } from "zod";
import { changeResult, effectReceipt, receiptRevision } from "./effect-receipt.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { once, request } from "./mail-action-wire.ts";
import { draftArgs, draftContent, draftSchema, requireDraft as check, type DraftOp } from "./mail-draft-review.ts";
import { address } from "./mail-effect-contracts.ts";
import { id, rights } from "./mail.ts";
import { referenceExample } from "./reference-format.ts";
import { graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const endpoint = "/me/messages/{message-id}";
const prefer = 'outlook.body-content-type="text"';
const fields = ["id", "parentFolderId", "changeKey", "conversationId", "isDraft", "subject", "body", "from", "sender",
  "replyTo", "toRecipients", "ccRecipients", "bccRecipients", "hasAttachments"];
const version = "v1.0";
const revision = "1";
const requiresRights = Object.freeze(["mail.read"]);
const source = { name: "me.GetMessages", path: endpoint, page: "message-get", select: [...fields, "internetMessageId"] };
const attachments = { name: "me.messages.ListAttachments", path: endpoint + "/attachments",
  page: "message-list-attachments", select: ["id"] };
const profile = { name: "me.user.GetUser", path: "/me", page: "user-get", select: ["id", "mail"] };
const drafts = { name: "me.GetMailFolders", path: "/me/mailFolders/{mailFolder-id}", page: "mailfolder-get", select: ["id"] };
const digest = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("base64url");

function url(path: string, value: string) {
  check(id.test(value));
  return new URL("https://graph.microsoft.com/v1.0" + path.replace(/\{[\w-]+\}/, encodeURIComponent(value)));
}

export function compileMailDraft(op: DraftOp) {
  const reply = op === "mail.createReplyAll";
  check(reply || op === "mail.createForward");
  const operationId = reply ? "me.messages.message.createReplyAll" : "me.messages.message.createForward";
  const path = endpoint + (reply ? "/createReplyAll" : "/createForward");
  const label = Object.freeze(reply ? {
    en: "Draft a reply to all", es: "Preparar un borrador de respuesta a todos", ja: "全員への返信の下書きを作成",
  } : {
    en: "Draft a forward", es: "Preparar un borrador de reenvío", ja: "転送の下書きを作成",
  });
  const guidance = Object.freeze({
    consequence: "Save one unsent draft in Outlook. The full plain-text quote and all intended addresses are shown. No attachments or Bcc. Outlook creates the draft and may change its text or recipients. Check the saved draft before sending it yourself.",
    reconcile: "Check Drafts in Outlook before trying again. A draft with different content or recipients may already exist.",
    changed: "Review the original message, quoted text and addresses again in Outlook.",
  });
  function helper(suffix: string, route: typeof source, conditions: object) {
    return Object.freeze({ id: op + "." + suffix, consumer: operationId, role: "preflight" as const, authority: op,
      version, target: "me", method: "GET", effect: "read", scope: route === profile ? "User.Read" : "Mail.Read",
      path: route.path, operationId: route.name, documentation: route.page,
      paging: route === attachments ? "page" : "single", projection: JSON.stringify(route.select),
      preconditions: JSON.stringify(conditions) });
  }
  const own = helper("identity", profile, { match: "oid", mailbox: "mail" });
  const destination = helper("drafts", drafts, { alias: "drafts" });
  const inspect = helper("preflight", source, { id: "id", prefer, isDraft: false });
  const files = helper("attachments", attachments, { id: "id", top: 1, empty: true });
  const saved = helper("saved", { ...source, select: fields }, { id: "receipt", prefer, isDraft: true, after: 201 });
  const savedFiles = helper("savedAttachments", attachments, { id: "receipt", top: 1, empty: true, after: 201 });
  const verify = helper("verify", source, { id: "id", prefer, unchanged: true, after: 201 });
  const preflights = Object.freeze([own, destination, inspect, files, saved, savedFiles, verify]);
  const args = z.toJSONSchema(draftSchema(op));
  const transport = Object.freeze({
    id: op, version, method: "POST", path, operationId, documentation: reply ? "message-createreplyall" : "message-createforward",
    scope: "Mail.ReadWrite", target: "me", effect: "write" as const, authority: op, role: "change" as const,
    paging: "single", projection: JSON.stringify({ status: "Completed" }),
    preconditions: JSON.stringify({ revision, args, requiresRights, mailReference: { arg: "id", kind: "message", thread: true, revision: "2" },
      recipients: reply ? "replyTo-or-from-and-visible-except-self" : "explicit-to-only",
      body: { message: { subject: reply ? "RE: " : "FW: ", body: "text-with-quoted-original", toRecipients: "to",
        ccRecipients: "cc", bccRecipients: [] } }, status: 201, receiptRevision, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const description = reply
    ? "Save an unsent reply-all with the reviewed addresses and a plain-text quote. No attachments or Bcc."
    : "Save an unsent forward with the specified To addresses and a plain-text quote. No attachments, Cc or Bcc.";
  const right = Object.freeze({ id: op, revision, effect: transport.effect, label: label.en, description,
    scopes: Object.freeze([transport.scope]), limits, requiresRights });
  const operation = Object.freeze({ op, right: op, effect: transport.effect, topic: "mail.drafts", source: "Outlook",
    label, terms: [label.en, label.es, label.ja].join(" "), args,
    example: Object.freeze({ id: referenceExample, body: "Thank you.", to: ["pat@example.test"], cc: [] }),
    result: changeResult, signature: op + "(id:string,body:string,to:string[],cc:string[]) -> " + changeResult });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    const { tid, oid } = grant.identity;
    function authorize() {
      grant.recheck();
      check(tid && oid && tid === grant.identity.tid && oid === grant.identity.oid);
      for (const expected of [right, ...rights]) {
        const matches = grant.rights.filter(r => r.id === expected.id);
        const current = matches[0];
        check(matches.length === 1 && current && current.revision === expected.revision &&
          current.effect === expected.effect && current.scopes.length === 1 && current.scopes[0] === expected.scopes[0] &&
          current.limits === ("limits" in expected ? expected.limits : undefined));
      }
    }
    authorize();
    const value = draftArgs(op, input);
    let state: { json: string; url: URL; payload: string; recheck(): void; verify(row: Record<string, unknown>): Promise<void> } | undefined;
    let prepared = false;
    let reviewing = false;
    async function review(): Promise<EffectReview> {
      check(!prepared && !reviewing);
      state = undefined;
      reviewing = true;
      try {
        authorize();
        const proof = await reader.resolveMail(grant, value.id, "message");
        check(proof.thread);
        function recheck() { authorize(); proof.recheck(); }
        async function get(role: typeof own, target: string) {
          const endpoint = url(role.path, target);
          endpoint.searchParams.set("$select", JSON.parse(role.projection).join(","));
          if (role.paging === "page") endpoint.searchParams.set("$top", "1");
          const text = role.operationId === source.name;
          recheck();
          const data = await grant.dispatch(op, bearer => {
            recheck();
            const controller = new AbortController();
            const wire = request(endpoint, bearer, controller, "GET");
            if (text) wire.headers.set("Prefer", prefer);
            return reader.prepareMail(grant, controller, async throttle => {
              recheck();
              const response = await once(wire, throttle);
              check((!response.url || response.url === wire.url) && (!text || response.headers.get("Preference-Applied") === prefer));
              return graphObject(response, 200);
            });
          });
          recheck();
          check(!Object.keys(data).some(k => k.endsWith("@odata.nextLink") || k.endsWith("@odata.deltaLink")));
          if (role.paging === "page") check(Array.isArray(data.value) && data.value.length === 0);
          else if (role !== destination) check(data.id === target);
          return data;
        }
        const self = address.safeParse((await get(own, oid)).mail);
        check(self.success);
        const folder = (await get(destination, "drafts")).id;
        check(typeof folder === "string" && id.test(folder));
        const content = draftContent(op, value, await get(inspect, proof.id), self.data);
        check(content.data.conversationId === proof.thread && (!proof.parent || content.data.parentFolderId === proof.parent));
        await get(files, proof.id);
        const original = digest(content.data);
        const approved = {
          title: label.en, fields: content.fields, expiresAt: proof.expiresAt,
          target: digest("/me/messages/" + encodeURIComponent(proof.id)),
          preconditions: { actor: digest([tid, oid, self.data]), source: original, folder: digest(folder), body: digest(content.payload) },
        };
        recheck();
        state = { json: JSON.stringify(approved), url: url(path, proof.id), payload: content.payload, recheck,
          async verify(row) {
            const receipt = content.verify(row, folder);
            const current = content.verify(await get(saved, receipt.id), folder);
            check(current.changeKey === receipt.changeKey);
            await get(savedFiles, receipt.id);
            const after = draftContent(op, value, await get(verify, proof.id), self.data);
            check(digest(after.data) === original);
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
      const wire = request(step.url, bearer, controller, "POST", step.payload);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const response = await once(wire, throttle);
          const receipt = await effectReceipt(response, wire.url, 201);
          if (receipt) return receipt;
          await step.verify(await graphObject(response, 201));
          return { status: "Completed" };
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: op, args: structuredClone(value), lock: digest([path, value.id]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresRights, requiresProof: true });
}
