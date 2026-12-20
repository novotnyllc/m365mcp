import { createHash } from "node:crypto";
import { z } from "zod";
import { address } from "./mail-effect-contracts.ts";
import { conversation, GraphError, id, object } from "./mail.ts";
import { referencePattern } from "./reference-format.ts";

export const categorize = "mail.folders.categorize";
export const flag = "mail.folders.flag";
export const create = "mail.rules.createCategory";
export type Filing = typeof categorize | typeof flag | typeof create;

const name = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cs}\p{Zl}\p{Zp}\p{Default_Ignorable_Code_Point}]+$/u)
  .refine(s => s === s.trim() && /[\p{L}\p{N}\p{P}\p{S}]/u.test(s));
const categoryId = z.string().regex(referencePattern).describe("Category reference from mail.categories.get.");
const target = {
  folderId: z.string().regex(referencePattern).describe("Folder reference from mail.folders.get for the selected message."),
  messageId: z.string().regex(referencePattern).describe("Reference from mail.folders.message."),
};
export const schemas = {
  [categorize]: z.strictObject({ ...target, categoryId, action: z.enum(["add", "remove"]) }),
  [flag]: z.strictObject({ ...target, flagStatus: z.enum(["flagged", "notFlagged"]) }),
  [create]: z.strictObject({ categoryId, displayName: name, subjectContains: name }),
};
export function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}
export function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

type Row = Record<string, unknown>;
type Get = (role: string, ids?: Record<string, string>) => Promise<{ row: Row; headers: Headers }>;
type Fields = { label: string; value: string }[];
type Context = {
  fields: Fields; state: string; payload: string; etag?: string;
  verify(row: Row, headers: Headers): Promise<void>;
};

function tag(data: Row, headers: Headers) {
  const header = headers.get("ETag");
  const etag = Object.hasOwn(data, "@odata.etag") ? data["@odata.etag"] : header;
  check(typeof etag === "string" && /^(?:W\/)?"[a-zA-Z0-9+/_=.:~-]{1,512}"$/.test(etag) &&
    (header === null || header === etag));
  return etag;
}

async function categoryName(get: Get, categoryId: string) {
  const { row } = await get("category", { categoryId });
  const parsed = name.safeParse(row.displayName);
  check(row.id === categoryId && parsed.success);
  return parsed.data;
}

async function folderPath(get: Get, start: string) {
  const { row: root } = await get("root", { folderId: "msgfolderroot" });
  check(typeof root.id === "string" && id.test(root.id));
  const path: { id: string; name: string }[] = [];
  for (let folderId = start; folderId !== root.id;) {
    check(path.length < 12 && !path.some(part => part.id === folderId));
    const { row } = await get("folder", { folderId });
    const parsed = name.safeParse(row.displayName);
    check(row.id === folderId && parsed.success && row.isHidden === false &&
      typeof row.parentFolderId === "string" && id.test(row.parentFolderId));
    path.unshift({ id: folderId, name: parsed.data });
    folderId = row.parentFolderId;
  }
  check(path.length);
  return { root: root.id, path };
}

const person = z.object({ emailAddress: z.object({ address }) });
const identity = z.object({
  id: z.string().regex(id), parentFolderId: z.string().regex(id), conversationId: z.string().regex(conversation),
  isDraft: z.literal(false), receivedDateTime: z.iso.datetime({ offset: true }), from: person,
  subject: z.string().max(1024).regex(/^[^\p{Cc}\p{Cs}\p{Cf}]*$/u),
});
const categoryKey = (value: string) => value.normalize("NFC").toLowerCase();
function categories(value: unknown) {
  const parsed = z.array(name).safeParse(value);
  check(parsed.success && new Set(parsed.data.map(categoryKey)).size === parsed.data.length);
  return parsed.data;
}
function simpleFlag(value: unknown) {
  check(object(value) && (value.flagStatus === "flagged" || value.flagStatus === "notFlagged") &&
    Object.entries(value).every(([k, v]) => k === "flagStatus" ||
      ["startDateTime", "dueDateTime", "completedDateTime"].includes(k) && v === null));
  return value.flagStatus;
}

type Message = z.infer<typeof schemas[typeof categorize | typeof flag]>;
export async function messageReview(get: Get, input: Message, ids: Record<string, string>): Promise<Context> {
  const { folderId, messageId, categoryId } = ids;
  check(folderId && messageId);
  const location = await folderPath(get, folderId);
  const label = "action" in input && categoryId ? await categoryName(get, categoryId) : undefined;
  const { row, headers } = await get("message", ids);
  const parsed = identity.safeParse(row);
  check(parsed.success && row.id === messageId && row.parentFolderId === folderId &&
    typeof row.changeKey === "string" && conversation.test(row.changeKey));
  const etag = tag(row, headers);
  const fields: Fields = [
    { label: "Source folder", value: location.path.map(part => JSON.stringify(part.name)).join(" / ") },
    { label: "Current subject", value: JSON.stringify(parsed.data.subject) },
    { label: "Original FROM", value: parsed.data.from.emailAddress.address },
    { label: "Received", value: parsed.data.receivedDateTime },
  ];
  let body: object;
  let before: string | string[];
  let matches: (value: Row) => boolean;
  if ("action" in input) {
    check(label);
    const previous = categories(row.categories);
    before = previous;
    const index = previous.findIndex(item => categoryKey(item) === categoryKey(label));
    check(input.action === "add" ? index === -1 : index !== -1 && previous[index] === label);
    const next = input.action === "add" ? [...previous, label] : previous.filter(item => item !== label);
    body = { categories: next };
    fields.push({ label: input.action === "add" ? "Add category" : "Remove category", value: JSON.stringify(label) },
      { label: "Before categories", value: JSON.stringify(previous) }, { label: "After categories", value: JSON.stringify(next) });
    matches = value => digest(categories(value.categories)) === digest(next);
  } else {
    before = simpleFlag(row.flag);
    check(before !== input.flagStatus);
    body = { flag: { flagStatus: input.flagStatus } };
    fields.push({ label: "Before flag", value: before }, { label: "After flag", value: input.flagStatus });
    matches = value => simpleFlag(value.flag) === input.flagStatus;
  }
  return {
    fields, state: digest([location, parsed.data, row.changeKey, etag, before, categoryId]), payload: JSON.stringify(body), etag,
    async verify(result, responseHeaders) {
      const actual = identity.safeParse(result);
      check(actual.success && digest(actual.data) === digest(parsed.data) && matches(result) &&
        typeof result.changeKey === "string" && conversation.test(result.changeKey) && result.changeKey !== row.changeKey);
      const reported = Object.hasOwn(result, "@odata.etag") || responseHeaders.has("ETag") ? tag(result, responseHeaders) : undefined;
      check(reported !== etag);
      const saved = await get("saved", ids);
      const reread = identity.safeParse(saved.row);
      const current = tag(saved.row, saved.headers);
      check(reread.success && digest(reread.data) === digest(parsed.data) && matches(saved.row) &&
        saved.row.changeKey === result.changeKey && current !== etag && (!reported || reported === current));
      if (label && categoryId) check(await categoryName(get, categoryId) === label);
    },
  };
}

const status = z.object({
  id: z.string().regex(id), displayName: name, sequence: z.int().positive(), isEnabled: z.boolean(),
});
async function ruleOrder(get: Get, role: string) {
  const { row } = await get(role);
  const result = z.array(status).safeParse(row.value);
  check(result.success);
  const list = result.data.sort((a, b) => a.sequence - b.sequence);
  check(new Set(list.map(item => item.id)).size === list.length &&
    list.every((item, index) => item.sequence === index + 1));
  return list;
}

// The only future action is assigning the exact category. An extension,
// recipient, forwarding action or unrecognized predicate cannot be approved.
// Even a null extra action or condition makes the 201 or readback uncertain.
// Creation may have succeeded, so return Unknown and never repeat the POST.
const assignment = z.strictObject({
  assignCategories: z.array(name).length(1), stopProcessingRules: z.literal(false),
});
const predicate = z.strictObject({ subjectContains: z.array(name).length(1) });
export async function ruleReview(get: Get, input: z.infer<typeof schemas[typeof create]>, ids: Record<string, string>): Promise<Context> {
  const { categoryId } = ids;
  check(categoryId);
  const label = await categoryName(get, categoryId);
  const prior = await ruleOrder(get, "rules");
  check(!prior.some(rule => categoryKey(rule.displayName) === categoryKey(input.displayName)));
  const sequence = prior.length + 1;
  const body = {
    displayName: input.displayName, sequence, isEnabled: false,
    conditions: { subjectContains: [input.subjectContains] }, actions: { assignCategories: [label], stopProcessingRules: false },
  };
  function confirm(value: Row) {
    const current = status.safeParse(value);
    const condition = predicate.safeParse(value.conditions);
    const action = assignment.safeParse(value.actions);
    check(current.success && current.data.displayName === input.displayName && current.data.sequence === sequence &&
      !current.data.isEnabled && value.hasError === false && value.isReadOnly === false &&
      !prior.some(rule => rule.id === current.data.id) && condition.success && action.success &&
      condition.data.subjectContains[0] === input.subjectContains && action.data.assignCategories[0] === label &&
      (value.exceptions == null || object(value.exceptions) && !Object.keys(value.exceptions).length));
    return current.data;
  }
  return {
    fields: [
      { label: "Inbox rule", value: JSON.stringify(input.displayName) },
      { label: "Rule position", value: String(sequence) },
      { label: "Subject contains", value: JSON.stringify(input.subjectContains) },
      { label: "Category if enabled", value: JSON.stringify(label) },
    ],
    state: digest([prior, categoryId, label]), payload: JSON.stringify(body),
    async verify(result) {
      const created = confirm(result);
      const saved = confirm((await get("saved", { ruleId: created.id })).row);
      check(created.id === saved.id && digest(await ruleOrder(get, "after")) === digest([...prior, saved]));
      check(await categoryName(get, categoryId) === label);
    },
  };
}
