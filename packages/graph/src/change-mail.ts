import { z } from "zod";
import type { ChangeSpec } from "./change.ts";
import { GraphError, object } from "./mail.ts";

const flagStatus = z.enum(["notFlagged", "flagged"]);
const color = z.string().regex(/^(none|preset(?:[0-9]|1[0-9]|2[0-4]))$/);
export const mailInputs = {
  categories: z.array(z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cs}]+$/u).refine(s => !!s.trim())).max(16)
    .refine(list => new Set(list).size === list.length),
  flag: z.strictObject({ flagStatus }), color, isEnabled: z.literal(false),
};

const folder = "/me/mailFolders/{mailFolder-id}";
const category = "/me/outlook/masterCategories/{outlookCategory-id}";
const rule = "/me/mailFolders/inbox/messageRules/{messageRule-id}";
const note = "/me/notes/{note-id}";
const message = "/me/messages/{message-id}";

function requireMail(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

// A documented GET scope describes the preflight only. It never grants the change or mailbox browsing.
export function checkMail(spec: ChangeSpec) {
  const { op, scope, method, path, documentation, operationId, version, preflight, fields } = spec;
  const names = fields.join(",");
  const mail = scope === "Mail.ReadWrite";
  const settings = scope === "MailboxSettings.ReadWrite";
  const notes = scope === "ShortNotes.ReadWrite";
  const stable = version === "v1.0";
  if (spec.guard === "create") {
    requireMail(stable && spec.target === "me" && method === "POST" && spec.status === 201 &&
      !preflight && !Object.keys(spec.ids).length && !Object.keys(spec.consumes).length);
    requireMail(mail && op === "mail.folders.create" && path === "/me/mailFolders" && names === "displayName" &&
      operationId === "me.CreateMailFolders" && documentation === "user-post-mailfolders" ||
      settings && op === "mail.categories.create" && path === "/me/outlook/masterCategories" && names === "displayName,color" &&
      operationId === "me.outlook.CreateMasterCategories" && documentation === "outlookuser-post-mastercategories");
    return;
  }
  requireMail(preflight);
  if (!mail && !settings && !notes) {
    requireMail(!/^\/me\/(?:messages|notes|outlook|mailFolders)(?:\/|$)/i.test(path) && !op.startsWith("mail.") && (!preflight.scope || preflight.scope === scope) &&
      (!("parentField" in spec) || spec.parentField === "parentEntityId" || spec.parentField === "planId") && fields.every(key => key !== "subject" && !Object.hasOwn(mailInputs, key)));
    return;
  }
  const getScope = preflight.scope ?? scope;
  const get = (id: string, doc: string, display: string) =>
    preflight.operationId === id && preflight.documentation === doc && preflight.display === display;
  requireMail(spec.target === "me");
  if (method === "POST") {
    requireMail(mail && getScope === scope && op === "mail.folders.createChild" && path === folder + "/childFolders" &&
      names === "displayName" && spec.parentField === "parentFolderId" && get("me.GetMailFolders", "mailfolder-get", "displayName") &&
      operationId === "me.mailFolders.CreateChildFolders" && documentation === "mailfolder-post-childfolders");
    return;
  }
  requireMail(method === "PATCH" && spec.status === 200);
  switch (path) {
    case folder:
      requireMail(mail && getScope === scope && op === "mail.folders.rename" && names === "displayName" &&
        get("me.GetMailFolders", "mailfolder-get", "displayName") &&
        operationId === "me.UpdateMailFolders" && documentation === "mailfolder-update");
      break;
    case note:
      requireMail(stable && notes && getScope === scope && op === "mail.notes.rename" && names === "subject" &&
        get("me.GetNotes", "note-get", "subject") && operationId === "me.UpdateNotes" && documentation === "note-update");
      break;
    case message:
      requireMail(version === "beta" && mail && getScope === "Mail.Read" && op === "mail.messages.organize" &&
        names === "categories,flag" && get("me.GetMessages", "message-get", "subject") &&
        operationId === "me.UpdateMessages" && documentation === "message-update");
      break;
    case category:
      requireMail(stable && settings && getScope === "MailboxSettings.Read" && op === "mail.categories.recolor" &&
        names === "color" && get("me.outlook.GetMasterCategories", "outlookcategory-get", "displayName") &&
        operationId === "me.outlook.UpdateMasterCategories" && documentation === "outlookcategory-update");
      break;
    case rule: {
      const issuer = spec.consumes.ruleId;
      requireMail(spec.ids["messageRule-id"] === "ruleId" && issuer?.kind === "mail.rule" && !issuer.global &&
        !issuer.parents?.length && issuer.from.length === 1 && issuer.from[0] === "mail.rules.get");
      requireMail(stable && settings && getScope === "MailboxSettings.Read" && op === "mail.rules.disable" &&
        names === "isEnabled" && get("v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}", "messagerule-get", "displayName") &&
        operationId === "v1.0:api/messagerule-update.md#PATCH /me/mailFolders/inbox/messageRules/{}" &&
        documentation === "messagerule-update");
      break;
    }
    default: throw new GraphError("unavailable");
  }
}

export function checkMailState(path: string, data: Record<string, unknown>, body: Record<string, unknown>) {
  if (path === message) {
    if ("categories" in body) requireMail(mailInputs.categories.safeParse(data.categories).success);
    if ("flag" in body) requireMail(object(data.flag) &&
      (flagStatus.safeParse(data.flag.flagStatus).success || data.flag.flagStatus === "complete") &&
      Object.entries(data.flag).every(([name, value]) => name === "flagStatus" || value === null));
  }
  if (path === category) requireMail(color.safeParse(data.color).success);
  if (path === rule) {
    const name = data.displayName;
    requireMail(data.isEnabled === true && typeof name === "string" && name.length <= 255 &&
      /[\p{L}\p{N}\p{P}\p{S}]/u.test(name) && !/[\p{Cc}\p{Cs}\p{Zl}\p{Zp}\p{Default_Ignorable_Code_Point}]/u.test(name));
  }
}
