import { z } from "zod";
import { changeResult, effectReceipt, receiptRevision } from "./effect-receipt.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { once, request } from "./mail-action-wire.ts";
import { categorize, check, create, digest, flag, messageReview, ruleReview, schemas, type Filing } from "./mail-filing-policy.ts";
import { GraphError, id } from "./mail.ts";
import { reads } from "./reads/mail.ts";
import { referenceExample, type Consumes } from "./references.ts";
import { graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const mailbox = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;
const folder = "/me/mailFolders/{mailFolder-id}";
const item = folder + "/messages/{message-id}";
const inbox = "/me/mailFolders/inbox/messageRules";
const labels = {
  [categorize]: { en: "Add or remove one message category", es: "Añadir o quitar una categoría de un mensaje", ja: "メールの分類項目を個別に追加または削除" },
  [flag]: { en: "Set or clear a simple follow-up flag", es: "Poner o quitar una marca sin fecha", ja: "日付なしのフラグを設定または解除" },
  [create]: { en: "Create a disabled Inbox category rule", es: "Crear una regla de categorías desactivada", ja: "無効な受信トレイの分類ルールを作成" },
};
const consequences = {
  [categorize]: "Change only this category on one message. Outlook receives the complete reviewed category list.",
  [flag]: "Change only the follow-up flag on one message. Scheduled and completed flags are excluded.",
  [create]: "Append a disabled rule. If later enabled in Outlook, it will assign this category to future Inbox messages whose subject contains the text shown. Earlier rules can prevent a match. Other rules will continue. Anyone with access may see the rule and categories. A simultaneous rule edit can change the order.",
};
const folderRef = { kind: "mail.folder", from: ["mail.folders.get"] };
const messageRef = { kind: "mail.folderMessage", from: ["mail.folders.message"], parents: ["folderId"] };
const categoryRef = { kind: "mail.category", from: ["mail.categories.get"] };
const slot: Record<string, string> = {
  "mailFolder-id": "folderId", "message-id": "messageId", "messageRule-id": "ruleId", "outlookCategory-id": "categoryId",
};
function url(version: string, path: string, ids: Record<string, string>) {
  return new URL("https://graph.microsoft.com/" + version + path.replace(/\{([\w-]+)\}/g, (_, key: string) => {
    const value = ids[slot[key]!];
    check(value && id.test(value));
    return encodeURIComponent(value);
  }));
}
function single(row: Record<string, unknown>) {
  check(!Object.keys(row).some(key => key.endsWith("@odata.nextLink") || key.endsWith("@odata.deltaLink")) &&
    !Object.hasOwn(row, "@removed"));
  return row;
}

export function compileFiling(op: Filing) {
  const rule = op === create;
  check(rule || op === categorize || op === flag);
  const method = rule ? "POST" : "PATCH";
  const status = rule ? 201 : 200;
  const version = "v1.0";
  const path = rule ? inbox : item;
  const operationId = rule ? "v1.0:api/mailfolder-post-messagerules.md#POST " + inbox : "me.mailFolders.UpdateMessages";
  const documentation = rule ? "mailfolder-post-messagerules" : "message-update";
  const scope = rule ? "MailboxSettings.ReadWrite" : "Mail.ReadWrite";
  const requiresRights = Object.freeze(rule ? ["mail.rules.list"] : []);
  const consumes: Consumes = {
    ...(!rule && { folderId: folderRef, messageId: messageRef }),
    ...(op !== flag && { categoryId: categoryRef }),
  };
  const label = Object.freeze(labels[op]);
  const guidance = Object.freeze({
    consequence: consequences[op] + (rule ? "" : " Anyone with access can see the change. The request checks the reviewed version, but another Outlook edit may still be lost."),
    reconcile: rule ? "Check the Inbox rule, its position and enabled state in Outlook before trying again." :
      "Check the message and its current categories and flag in Outlook before trying again.",
    changed: rule ? "Review the current Inbox rule order and category in Outlook." :
      "Check the current folder, message and version in Outlook and review the change again.",
  });
  const settings = "MailboxSettings.Read";
  function read(role: string, path: string, operationId: string, documentation: string, scope: string,
    projection: string[], checks: object, version: "v1.0" | "beta" = "v1.0") {
    return Object.freeze({ id: op + "." + role, role: "preflight" as const, authority: op, consumer: transportId,
      method: "GET", effect: "read", target: "me", paging: path === inbox ? "page" : "single",
      version, path, operationId, documentation, scope, projection: JSON.stringify(projection),
      preconditions: JSON.stringify(checks) });
  }
  const transportId = operationId;
  const list = "v1.0:api/mailfolder-list-messagerules.md#GET " + inbox;
  const order = ["id", "displayName", "sequence", "isEnabled"];
  const fields = ["id", "parentFolderId", "conversationId", "subject", "receivedDateTime", "from", "changeKey", "isDraft",
    op === flag ? "flag" : "categories"];
  const preflights = Object.freeze([
    ...(op === flag ? [] : [read("category", "/me/outlook/masterCategories/{outlookCategory-id}",
      "me.outlook.GetMasterCategories", "outlookcategory-get", settings, ["id", "displayName"], { id: "categoryId", verifyAfter: true })]),
    ...(rule ? [
      read("rules", inbox, list, "mailfolder-list-messagerules", settings, order, { complete: true, contiguous: true }),
      read("saved", inbox + "/{messageRule-id}", "v1.0:api/messagerule-get.md#GET " + inbox + "/{}",
        "messagerule-get", settings, [...order, "hasError", "isReadOnly", "conditions", "actions", "exceptions"],
        { id: "receipt", after: 201, isEnabled: false }),
      read("after", inbox, list, "mailfolder-list-messagerules", settings, order, { after: 201, appendedOnly: true }),
    ] : [
      // Keep the ancestry lookup on the same pinned route as the protected
      // mail.folders.get issuer. At docs bb9ba2fd, api-reference/{beta,v1.0}/
      // resources/mailfolder.md lists parentFolderId and isHidden in both.
      // Only beta lists wellKnownName, used by the issuer to identify built-in
      // folders across locales. The ancestry walk itself needs no extra fields.
      read("root", folder, "me.GetMailFolders", "mailfolder-get", "Mail.ReadBasic", ["id"], { alias: "msgfolderroot" }, "beta"),
      read("folder", folder, "me.GetMailFolders", "mailfolder-get", "Mail.ReadBasic",
        ["id", "parentFolderId", "displayName", "isHidden"], { id: "folderId", bound: 12, isHidden: false }, "beta"),
      read("message", item, "me.mailFolders.GetMessages", "message-get", "Mail.ReadBasic", fields,
        { id: "messageId", parent: "folderId", isDraft: false, etag: true }),
      read("saved", item, "me.mailFolders.GetMessages", "message-get", "Mail.ReadBasic", fields,
        { id: "messageId", parent: "folderId", after: 200, changedVersion: true }),
    ]),
  ]);
  const args = z.toJSONSchema(schemas[op]);
  const body = rule ? { isEnabled: false, sequence: "append", displayName: "displayName",
    conditions: { subjectContains: ["subjectContains"] }, actions: { assignCategories: ["categoryId"], stopProcessingRules: false } } :
    op === flag ? { flag: { flagStatus: "flagStatus" } } : { categories: "add-or-remove-one" };
  const transport = Object.freeze({
    id: op, version, method, path, operationId, documentation, scope, target: "me", effect: "write" as const,
    authority: op, role: "change" as const, paging: "single", projection: JSON.stringify({ status: "Completed" }),
    preconditions: JSON.stringify({ revision: "1", args, consumes, requiresRights, body, guard: rule ? "appendDisabled" : "etag",
      status, receiptRevision, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const right = Object.freeze({ id: op, revision: "1", effect: transport.effect, label: label.en,
    scopes: Object.freeze([scope]), limits, description: consequences[op] });
  const example = rule ? { categoryId: referenceExample, displayName: "Project updates", subjectContains: "Project" } :
    { folderId: referenceExample, messageId: referenceExample, ...(op === flag ? { flagStatus: "flagged" } :
      { categoryId: referenceExample, action: "add" }) };
  const operation = Object.freeze({ op, right: op, effect: transport.effect, topic: rule ? "mail.rules" : "mail.folders",
    source: "Outlook", label, terms: Object.values(label).join(" "), args, example: Object.freeze(example),
    result: changeResult, signature: op + "(" + Object.keys(example).map(key => key + ":string").join(",") + ") -> " + changeResult });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    const dependencies = requiresRights.map(key => reads.find(entry => key === entry.right.id)!.right);
    const actor = digest([grant.identity.tid, grant.identity.oid]);
    function authorize() {
      grant.recheck();
      check(mailbox.test(grant.identity.tid) && mailbox.test(grant.identity.oid) &&
        digest([grant.identity.tid, grant.identity.oid]) === actor);
      for (const expected of [right, ...dependencies]) {
        const matches = grant.rights.filter(item => item.id === expected.id);
        const current = matches[0];
        check(matches.length === 1 && current && current.revision === expected.revision && current.effect === expected.effect &&
          current.limits === expected.limits && current.scopes.length === 1 && current.scopes[0] === expected.scopes[0]);
      }
    }
    authorize();
    const parsed = schemas[op].safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const value = parsed.data;
    const refs = Object.fromEntries(Object.keys(consumes).map(key => [key, Reflect.get(value, key)]));
    let state: { json: string; endpoint: URL; recheck(): void; preview: Awaited<ReturnType<typeof messageReview>> } | undefined;
    let reviewing = false;
    let prepared = false;
    async function review(): Promise<EffectReview> {
      check(!reviewing && !prepared);
      reviewing = true;
      state = undefined;
      try {
        authorize();
        const proof = await reader.resolveChange(grant, consumes, refs);
        const ids: Record<string, string> = {};
        for (const [key, value] of Object.entries(proof.args)) {
          check(typeof value === "string" && id.test(value));
          ids[key] = value;
        }
        function recheck() { authorize(); proof.recheck(); }
        async function get(role: string, args: Record<string, string> = {}) {
          const read = preflights.find(step => step.id === op + "." + role);
          check(read);
          const target = url(read.version, read.path, args);
          target.searchParams.set("$select", JSON.parse(read.projection).join(","));
          recheck();
          const result = await grant.dispatch(op, bearer => {
            recheck();
            const controller = new AbortController();
            const wire = request(target, bearer, controller, "GET");
            return reader.prepareMail(grant, controller, async throttle => {
              recheck();
              const response = await once(wire, throttle);
              check(!response.url || response.url === wire.url);
              return { row: single(await graphObject(response, 200)), headers: response.headers };
            });
          });
          recheck();
          return result;
        }
        const preview = "displayName" in value ? await ruleReview(get, value, ids) : await messageReview(get, value, ids);
        const approved = { title: label.en, fields: preview.fields, expiresAt: proof.expiresAt,
          target: digest(rule ? inbox : [item, ids.messageId]),
          preconditions: { actor, state: preview.state, payload: digest(preview.payload) } };
        recheck();
        state = { preview, endpoint: url(version, path, ids), recheck, json: JSON.stringify(approved) };
        return approved;
      } finally {
        reviewing = false;
      }
    }
    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      check(step && !prepared && step.json === JSON.stringify(approved));
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      const { payload, etag } = step.preview;
      const wire = request(step.endpoint, bearer, controller, method, payload);
      if (method === "PATCH") {
        check(etag);
        wire.headers.set("If-Match", etag);
      }
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const response = await once(wire, throttle);
          const receipt = await effectReceipt(response, wire.url, status);
          if (receipt) return receipt;
          await step.preview.verify(single(await graphObject(response, status)), response.headers);
          step.recheck();
          return { status: "Completed" };
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: op, args: structuredClone(value), lock: digest([path, refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, requiresProof: true, plan });
}
