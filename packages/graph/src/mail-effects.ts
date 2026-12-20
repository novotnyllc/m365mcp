import { createHash } from "node:crypto";
import { boundedText } from "@m365mcp/broker/src/body.ts";
import type { MailProof } from "./mail-references.ts";
import { editBody } from "./draft-body.ts";
import { conversation, detail, GraphError, id, object } from "./mail.ts";
import { address, effectRights, normalize, removalRight } from "./mail-effect-contracts.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

export { effectOperations, effectRights } from "./mail-effect-contracts.ts";

export const effectRoutes = [
  { method: "POST", version: "v1.0", path: "/me/messages/{message-id}/move", operationId: "me.messages.message.move" },
  { method: "POST", version: "v1.0", path: "/me/messages", operationId: "me.CreateMessages" },
  { method: "POST", version: "v1.0", path: "/me/messages/{message-id}/createReply", operationId: "me.messages.message.createReply" },
  { method: "PATCH", version: "v1.0", path: "/me/messages/{message-id}", operationId: "me.UpdateMessages" },
  { method: "POST", version: "v1.0", path: "/me/sendMail", operationId: "me.sendMail" },
  { method: "GET", version: "v1.0", path: "/me/mailFolders/{mailFolder-id}", operationId: "me.GetMailFolders" },
] as const;
const [move, create, reply, edit, send, folder] = effectRoutes;
const base64Id = /^[A-Za-z0-9+/_-]{1,512}={0,2}$/;
const groups = ["to", "cc", "bcc"] as const;
type People = Record<typeof groups[number], string[]>;
type Field = { label: string; value: string };
type FolderContext = { continuity: string; root: string; deleted: string; source: string[]; destination: string[] };
export type MailReview = {
  expiresAt?: number; title: string; fields: readonly Field[]; changeKey?: string; etag?: string; removal?: true; preconditions?: FolderContext;
};
export type MailOutcome = { status: "Completed" | "Accepted" | "Rejected" | "Unknown"; id?: string; referenceExpiresAt?: number; conflict?: boolean };
type State = {
  review: string;
  target?: string;
  moved?: { parent: string; thread: string };
  recheck(): void;
  etag?: string;
  removal: boolean;
  route: Exclude<typeof effectRoutes[number], typeof folder>;
  body: string;
  validate?: (data: Record<string, unknown>) => boolean;
};

function verified(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

function requireRemoval(grant: GraphGrant) {
  grant.recheck();
  if (!grant.rights.some(r => r.id === removalRight.id && r.revision === removalRight.revision &&
    r.effect === removalRight.effect && r.scopes.length === 1 && r.scopes[0] === removalRight.scopes[0])) {
    throw new GraphError("unavailable");
  }
}

function recipients(value: unknown) {
  verified(Array.isArray(value) && value.length <= 500);
  return value.map(item => {
    verified(object(item) && object(item.emailAddress));
    const parsed = address.safeParse(item.emailAddress.address);
    verified(parsed.success);
    return parsed.data;
  });
}

function people(data: Record<string, unknown>): People {
  return { to: recipients(data.toRecipients), cc: recipients(data.ccRecipients), bcc: recipients(data.bccRecipients) };
}

function recipientFields(list: People, prefix = "") {
  return groups.map(key => ({ label: prefix + key.toUpperCase(), value: list[key].join(", ") || "(none)" }));
}

function recipientBody(args: Partial<People>) {
  const body: Record<string, unknown> = {};
  for (const key of groups) {
    if (args[key]) body[key + "Recipients"] = args[key].map(address => ({ emailAddress: { address } }));
  }
  return body;
}

type Body = { contentType: string; content: string };

function matches(data: Record<string, unknown>, list: People, expected?: Body) {
  return data.isDraft === true && JSON.stringify(people(data)) === JSON.stringify(list) &&
    (!expected || object(data.body) && typeof data.body.contentType === "string" &&
      data.body.contentType.toLowerCase() === expected.contentType.toLowerCase() && data.body.content === expected.content);
}

// Graph excludes inline items from hasAttachments. A nonempty expansion still
// contradicts a plain-text draft request even when this flag is false.
function noAttachments(data: Record<string, unknown>) {
  return data.hasAttachments === false && !Object.hasOwn(data, "attachments@odata.nextLink") &&
    (!Object.hasOwn(data, "attachments") || (Array.isArray(data.attachments) && data.attachments.length === 0));
}

function url(route: typeof effectRoutes[number] | typeof detail, target?: string) {
  return new URL(`https://graph.microsoft.com/${route.version}${route.path.replace(/\{[^}]+\}/, encodeURIComponent(target ?? ""))}`);
}

// Keep the provider's opaque validator exactly as returned. Never construct one
// from changeKey or accept a wildcard, list of validators or conflicting sources.
function draftTag(data: Record<string, unknown>, headers: Headers) {
  const header = headers.get("ETag");
  const tag = Object.hasOwn(data, "@odata.etag") ? data["@odata.etag"] : header;
  verified(typeof tag === "string" && /^(?:W\/)?"[A-Za-z0-9+/_=.:~-]{1,512}"$/.test(tag) &&
    (header === null || header === tag));
  return tag;
}

function request(target: URL, bearer: string, controller: AbortController, state?: State, sourceBody?: boolean) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (state) headers.set("Content-Type", "application/json");
  if (state?.route.method === "PATCH") {
    verified(state.etag);
    headers.set("If-Match", state.etag);
  }
  if (sourceBody) headers.set("Prefer", "outlook.allow-unsafe-html");
  return new Request(target, {
    method: state?.route.method ?? "GET", headers, body: state?.body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
  });
}

async function once(wire: Request, throttle: (wait: number) => void) {
  try {
    const response = await fetch(wire);
    if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
    return response;
  } catch {
    throw new GraphError("provider_error");
  }
}

async function outcome(wire: Request, state: State, throttle: (wait: number) => void): Promise<MailOutcome> {
  try {
    const response = await once(wire, throttle);
    const { status } = response;
    if (response.redirected || status >= 300) {
      void response.body?.cancel().catch(() => {});
      if (!response.redirected) {
        if ([404, 409, 410, 412].includes(status)) return { status: "Rejected", conflict: true };
        if ([400, 401, 403, 405, 413, 415, 422, 429].includes(status)) return { status: "Rejected" };
      }
    } else if (state.route === send) {
      const empty = !response.body || await boundedText(response, 1) === "";
      if (status === 202 && empty) return { status: "Accepted" };
    } else {
      const data = await graphObject(response, state.route === edit ? 200 : 201);
      if (state.route === edit && (Object.hasOwn(data, "@odata.etag") || response.headers.has("ETag"))) {
        verified(draftTag(data, response.headers) !== state.etag);
      }
      if (!Object.hasOwn(data, "@odata.nextLink") && typeof data.id === "string" && id.test(data.id) && state.validate?.(data)) {
        return { status: "Completed", id: data.id };
      }
    }
  } catch {
    // The provider may have committed before an interrupted or unreadable response.
  }
  return { status: "Unknown" };
}

export function mailEffect(grant: GraphGrant, op: string, args: unknown, reader: MailReader) {
  const right = effectRights.find(item => item.id === op);
  function authorize() {
    grant.recheck();
    if (!right || !grant.rights.some(r => r.id === op && r.revision === right.revision && r.effect === right.effect &&
      right.scopes.every(scope => r.scopes.includes(scope)))) throw new GraphError("unavailable");
  }
  authorize();
  const action = normalize(op, args);
  const lock = "id" in action.args ? action.args.id : undefined;
  let state: State | undefined;

  async function inspect(route: typeof detail | typeof folder, target: string, select: string, recheck: () => void) {
    recheck();
    const resource = url(route, target);
    resource.searchParams.set("$select", select);
    return grant.dispatch(op, bearer => {
      const controller = new AbortController();
      const wire = request(resource, bearer, controller, undefined, select.split(",").includes("body"));
      return reader.prepareMail(grant, controller, async throttle => {
        recheck();
        const response = await once(wire, throttle);
        const data = await graphObject(response, 200);
        const lookup = route === folder && (target === "deleteditems" || target === "msgfolderroot") && select === "id";
        verified((lookup ? typeof data.id === "string" && id.test(data.id) : data.id === target) &&
          !Object.hasOwn(data, "@odata.nextLink"));
        const etag = route === detail && action.op === "mail.editDraft" ? draftTag(data, response.headers) : undefined;
        return { data, etag };
      });
    });
  }

  // Resolve aliases independently of localized folder names. Share ancestor
  // reads within one review only and reject partial paths or parent cycles.
  async function folderPaths(source: string, destination: string, recheck: () => void) {
    const root = (await inspect(folder, "msgfolderroot", "id", recheck)).data.id;
    const deleted = (await inspect(folder, "deleteditems", "id", recheck)).data.id;
    verified(typeof root === "string" && typeof deleted === "string" && root !== deleted);
    const seen = new Map<string, { name: string; parent: string }>();
    async function path(start: string) {
      const ids: string[] = [];
      const names: string[] = [];
      for (let cursor = start; cursor !== root;) {
        verified(!ids.includes(cursor));
        let item = seen.get(cursor);
        if (!item) {
          // Up to 15 GETs per review including message and special folders.
          verified(seen.size < 12);
          const { displayName, parentFolderId } = (await inspect(folder, cursor, "id,displayName,parentFolderId", recheck)).data;
          verified(typeof displayName === "string" && displayName.isWellFormed() && displayName.trim() &&
            displayName.length <= 1024 && !/[\p{Cc}\p{Cf}]/u.test(displayName) &&
            typeof parentFolderId === "string" && id.test(parentFolderId));
          item = { name: displayName, parent: parentFolderId };
          seen.set(cursor, item);
        }
        ids.unshift(cursor);
        names.unshift(JSON.stringify(item.name));
        cursor = item.parent;
      }
      verified(names.length);
      return { ids, label: names.join(" / ") };
    }
    const from = await path(source);
    const to = await path(destination);
    verified(from.label !== to.label);
    return {
      from: from.label, to: to.label, removal: to.ids.includes(deleted),
      preconditions: { root, deleted, source: from.ids, destination: to.ids },
    };
  }

  async function review(): Promise<MailReview> {
    state = undefined;
    authorize();
    const fields: Field[] = [];
    let changeKey: string | undefined;
    let etag: string | undefined;
    let removal = false;
    let preconditions: FolderContext | undefined;
    let moved: State["moved"];
    let proof: MailProof | undefined;
    let destination: MailProof | undefined;
    function recheck() {
      authorize();
      proof?.recheck();
      destination?.recheck();
    }
    function finish(title: string, route: State["route"], body: object, validate?: State["validate"]) {
      const review: MailReview = { title, fields, changeKey,
        ...(proof && { expiresAt: Math.min(proof.expiresAt, destination?.expiresAt ?? Infinity) }),
        ...(etag && { etag }), ...(removal && { removal: true }), ...(preconditions && { preconditions }) };
      recheck();
      state = { recheck, target: proof?.id, moved, review: JSON.stringify(review), etag, removal, route, body: JSON.stringify(body), validate };
      return review;
    }
    if (action.op === "mail.send" || action.op === "mail.createDraft") {
      const { subject, body, to, cc = [], bcc = [] } = action.args;
      const list = { to, cc, bcc };
      fields.push(...recipientFields(list), { label: "Subject", value: subject }, { label: "Plain text", value: body });
      const message = { subject, body: { contentType: "Text", content: body }, ...recipientBody(action.args) };
      if (action.op === "mail.send") return finish("Send new message", send, { message });
      return finish("Create unsent draft", create, message, data =>
        data.subject === subject && noAttachments(data) && matches(data, list, message.body));
    }

    proof = await reader.resolveMail(grant, action.args.id, "message");
    if (action.op === "mail.move") destination = await reader.resolveMail(grant, action.args.destinationId, "folder");
    const target = proof.id;
    const select = action.op === "mail.move" ? "parentFolderId,conversationId,internetMessageId" :
      action.op === "mail.createReply" ?
        "sender,from,replyTo,toRecipients,ccRecipients,bccRecipients,conversationId,hasAttachments" :
        "toRecipients,ccRecipients,bccRecipients" + (action.args.body ? ",body" : "");
    const columns = new Set(select.split(","));
    if (proof.thread) columns.add("conversationId");
    if (proof.parent) columns.add("parentFolderId");
    const inspected = await inspect(detail, target, "id,changeKey,isDraft,subject," + [...columns].join(","), recheck);
    const current = inspected.data;
    verified((!proof.thread || current.conversationId === proof.thread) && (!proof.parent || current.parentFolderId === proof.parent));
    etag = inspected.etag;
    verified(typeof current.changeKey === "string" && base64Id.test(current.changeKey) &&
      typeof current.isDraft === "boolean" && (current.subject === null ||
      typeof current.subject === "string" && current.subject.isWellFormed()));
    changeKey = current.changeKey;
    const messageId = { label: "Message ID", value: target };
    if (action.op !== "mail.move") fields.push(messageId);
    fields.push({ label: "Current subject", value: current.subject ?? "" });

    if (action.op === "mail.move") {
      verified(destination);
      const destinationId = destination.id;
      verified(typeof current.parentFolderId === "string" && id.test(current.parentFolderId) && current.parentFolderId !== destinationId);
      // A move creates a new Outlook item. The folder, draft flag and subject
      // alone cannot distinguish two messages, even within one conversation.
      const { conversationId, internetMessageId } = current;
      verified(typeof conversationId === "string" && conversation.test(conversationId) &&
        typeof internetMessageId === "string" && internetMessageId.length <= 1024 &&
        internetMessageId.trim() && internetMessageId.isWellFormed() && !/[\p{Cc}\p{Cf}]/u.test(internetMessageId));
      const paths = await folderPaths(current.parentFolderId, destinationId, recheck);
      const continuity = createHash("sha256").update(JSON.stringify([conversationId, internetMessageId, current.subject])).digest("base64url");
      preconditions = { ...paths.preconditions, continuity };
      moved = { parent: destinationId, thread: conversationId };
      verified(!destination.parent || (preconditions.destination.at(-2) ?? preconditions.root) === destination.parent);
      removal = paths.removal;
      if (removal) requireRemoval(grant);
      fields.push({ label: "Draft", value: current.isDraft ? "Yes" : "No" },
        { label: "Source folder", value: paths.from }, { label: "Destination folder", value: paths.to });
      if (removal) fields.push({ label: "Removal", value: "Move to Deleted Items. This does not permanently delete the message." });
      fields.push(messageId, { label: "Source folder ID", value: current.parentFolderId }, { label: "Destination ID", value: destinationId });
      return finish("Move message", move, { destinationId }, data =>
        data.id !== target && data.parentFolderId === destinationId && data.isDraft === current.isDraft &&
        data.conversationId === conversationId && data.internetMessageId === internetMessageId && data.subject === current.subject);
    }
    if (action.op === "mail.createReply") {
      verified(!current.isDraft && typeof current.conversationId === "string" && base64Id.test(current.conversationId));
      verified(typeof current.hasAttachments === "boolean");
      const sender = recipients([current.sender]);
      const from = recipients([current.from]);
      const replyTo = recipients(current.replyTo);
      const list = { to: replyTo.length ? replyTo : from, cc: [], bcc: [] };
      const { body } = action.args;
      fields.push({ label: "Conversation ID", value: current.conversationId },
        { label: "Original sender", value: sender.join() }, { label: "Original FROM", value: from.join() },
        { label: "Original Reply-To", value: replyTo.join(", ") || "(none)" }, ...recipientFields(people(current), "Original "),
        { label: "Original non-inline attachments", value: current.hasAttachments ? "Yes" : "No" },
        ...recipientFields(list), { label: "Reply text", value: body },
        { label: "Reply attachments", value: "No attachments requested. Check the unsent draft for inline content in Outlook before sending." });
      const message = { body: { contentType: "Text", content: body } };
      return finish("Create unsent reply", reply, { message },
        data => data.id !== target && data.conversationId === current.conversationId && noAttachments(data) && matches(data, list, message.body));
    }

    verified(current.isDraft);
    const before = people(current);
    const { subject, body, to = before.to, cc = before.cc, bcc = before.bcc } = action.args;
    const after = { to, cc, bcc };
    const patch = recipientBody(action.args);
    fields.push(...recipientFields(before, "Current "), ...recipientFields(after, "Resulting "));
    if (subject !== undefined) {
      fields.push({ label: "New subject", value: subject });
      patch.subject = subject;
    }
    let updatedBody: Body | undefined;
    if (body) {
      const { contentType, content, source } = editBody(current.body, body);
      fields.push({ label: "Find", value: body.find }, { label: "Replace with", value: body.replace },
        { label: "Current " + contentType, value: source }, { label: "New " + contentType, value: content });
      updatedBody = { contentType, content };
      patch.body = updatedBody;
    }
    fields.push({ label: "Concurrent edits", value:
      "This request checks the reviewed version. Outlook rejected stale subject changes in testing. Body and recipient changes remain unverified, and an unsynced Outlook save may still overwrite an edit." });
    return finish("Edit existing draft in place", edit, patch, data => data.id === target && matches(data, after, updatedBody) &&
      typeof data.changeKey === "string" && base64Id.test(data.changeKey) && data.changeKey !== changeKey &&
      data.subject === (subject ?? current.subject));
  }

  function prepare(approved: MailReview, bearer: string) {
    const step = state;
    state = undefined;
    authorize();
    if (!step || JSON.stringify(approved) !== step.review) throw new GraphError("unavailable");
    step.recheck();
    const { removal } = step;
    if (removal) requireRemoval(grant);
    const controller = new AbortController();
    const wire = request(url(step.route, step.target), bearer, controller, step);
    return reader.prepareMail(grant, controller, throttle => {
      step.recheck();
      if (removal) requireRemoval(grant);
      return outcome(wire, step, throttle).then(async result => {
        if (!result.id) return result;
        // Losing local reference storage cannot undo a verified provider success.
        try {
          return { status: result.status, ...await reader.mailResult(grant, op, result.id, step.moved) };
        } catch {
          return { status: result.status };
        }
      });
    });
  }

  return {
    right: op, transportRevision: JSON.stringify(op === "mail.move" ? [6, effectRoutes, detail, "msgfolderroot", "deleteditems", removalRight] :
      [op === "mail.createReply" || op === "mail.createDraft" || op === "mail.editDraft" ? 4 : 2, effectRoutes, detail]),
    args: structuredClone(action.args), lock, review, prepare,
  };
}
