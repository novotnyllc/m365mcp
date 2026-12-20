import { groupCalendarPolicy } from "./calendar-group.ts";
import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { photoPolicy } from "./people-photo.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const membership = "mail.groups.memberships";
const group = {
  args: { groupId: "guid" }, ids: { "group-id": "groupId" },
  consumes: { groupId: { kind: "mail.group", from: [membership] } },
} as const;
const producer = {
  op: membership, target: "me", version: "v1.0", method: "GET", effect: "read", revision: "1", groupMail: true,
  scope: "GroupMember.Read.All", operationId: "me.ListMemberOf", documentation: "user-list-memberof",
  path: "/me/memberOf", paging: "page", fields: { id: "guid", displayName: "string" },
  produces: { field: "id", kind: "mail.group" },
} as const;
const probe = {
  operationId: producer.operationId, method: producer.method, version: producer.version,
  path: producer.path, documentation: producer.documentation, scope: producer.scope,
  authority: membership, body: null, select: ["id", "groupTypes"], top: 999,
} as const;

const base = "/groups/{group-id}";
const conversation = {
  args: { ...group.args, conversationId: "id" },
  ids: { ...group.ids, "conversation-id": "conversationId" },
  consumes: { ...group.consumes, conversationId: {
    kind: "mail.groupConversation", from: ["mail.groups.conversations"], parents: ["groupId"],
  } },
} as const;
const read = {
  method: "GET", target: "groups", scope: "Group-Conversation.Read.All", version: "v1.0",
  revision: "1", groupMail: true, effect: "read",
} as const;
const summary = { id: "id", topic: { nullable: "string" }, lastDeliveredDateTime: "string", hasAttachments: "boolean" } as const;
const post = { id: "id", receivedDateTime: "string", hasAttachments: "boolean" } as const;
const attachment = {
  id: "id", name: { nullable: "string" }, contentType: { nullable: "string" }, size: "number", isInline: "boolean",
} as const;

function branch(nested: boolean) {
  const source = nested ? conversation : group;
  const prefix = nested ? "groups.conversations" : "groups";
  const path = base + (nested ? "/conversations/{conversation-id}" : "") + "/threads";
  const item = path + "/{conversationThread-id}";
  const posts = item + "/posts";
  const threadsOp = nested ? "mail.groups.conversationThreads" : "mail.groups.threads";
  const postsOp = nested ? "mail.groups.conversationPosts" : "mail.groups.posts";
  const thread = {
    args: { ...source.args, threadId: "id" },
    ids: { ...source.ids, "conversationThread-id": "threadId" },
    consumes: { ...source.consumes, threadId: {
      kind: "mail.groupThread", from: [threadsOp], parents: Object.keys(source.args),
    } },
  } as const;
  const message = {
    args: { ...thread.args, postId: "id" },
    ids: { ...thread.ids, "post-id": "postId" },
    consumes: { ...thread.consumes, postId: {
      kind: "mail.groupPost", from: [postsOp], parents: Object.keys(thread.args),
    } },
  } as const;
  const matchArgs = nested ? { conversationThreadId: "threadId", conversationId: "conversationId" } :
    { conversationThreadId: "threadId" } as Record<string, string>;
  return [
    { ...read, ...source, op: threadsOp, operationId: prefix + ".ListThreads", path, paging: "page",
      documentation: nested ? "conversation-list-threads" : "group-list-threads", fields: summary,
      ...(nested && { skipTop: true as const }), produces: { field: "id", kind: "mail.groupThread" } },
    { ...read, ...thread, op: nested ? "mail.groups.conversationThread" : "mail.groups.thread",
      operationId: prefix + ".GetThreads", path: item, paging: "single",
      documentation: "conversationthread-get", fields: { ...summary, isLocked: "boolean" } },
    { ...read, ...thread, op: postsOp, operationId: prefix + ".threads.ListPosts", path: posts,
      paging: "page", skipTop: true, documentation: "conversationthread-list-posts", fields: post,
      produces: { field: "id", kind: "mail.groupPost" }, matchArgs },
    { ...read, ...message, op: nested ? "mail.groups.conversationPost" : "mail.groups.post",
      operationId: prefix + ".threads.GetPosts", path: posts + "/{post-id}", paging: "single",
      documentation: "post-get", fields: { ...post, categories: ["string"], lastModifiedDateTime: "string" }, matchArgs },
    { ...read, ...message, op: nested ? "mail.groups.conversationAttachments" : "mail.groups.attachments",
      operationId: prefix + ".threads.posts.ListAttachments", path: posts + "/{post-id}/attachments", paging: "page",
      documentation: "post-list-attachments", fields: attachment, produces: { field: "id", kind: "mail.groupAttachment" } },
  ] as const;
}

const selected = [
  producer,
  { ...read, ...group, op: "mail.groups.conversations", path: base + "/conversations", paging: "page",
    operationId: "groups.ListConversations", documentation: "group-list-conversations", fields: summary,
    skipTop: true, produces: { field: "id", kind: "mail.groupConversation" } },
  ...branch(false), ...branch(true),
] as const;

const directory = { ...read, ...group, scope: producer.scope } as const;
const directoryReads = [
  { ...directory, op: "mail.groups.summary", path: base, paging: "single",
    operationId: "groups.group.GetGroup", documentation: "group-get",
    fields: { id: "guid", displayName: "string", visibility: { nullable: "string" } } },
  { ...directory, op: "mail.groups.members", path: base + "/members", paging: "page",
    operationId: "groups.ListMembers", documentation: "group-list-members",
    fields: { displayName: { nullable: "string" } } },
  { ...directory, op: "mail.groups.owners", path: base + "/owners", paging: "page",
    operationId: "groups.ListOwners", documentation: "group-list-owners",
    fields: { displayName: { nullable: "string" } } },
] as const;

export function groupDirectorySpecs() { return structuredClone(directoryReads); }

const planner = {
  ...read, ...group, op: "tasks.planner.membershipPlans", scope: "Tasks.Read", version: "beta",
  operationId: "groups.planner.ListPlans", documentation: "plannergroup-list-plans", path: base + "/planner/plans",
  paging: "page", fields: { title: "string", createdDateTime: { nullable: "string" } }, matchArgs: { "container.containerId": "groupId" },
} as const;

export function groupMailSpecs() { return structuredClone(selected); }

function validate(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

function unified(row: unknown) {
  validate(object(row) && typeof row["@odata.type"] === "string");
  if (row["@odata.type"] !== "#microsoft.graph.group") return false;
  validate(Array.isArray(row.groupTypes) && row.groupTypes.every(item => typeof item === "string"));
  return row.groupTypes.includes("Unified");
}

type Policy = {
  select?: readonly string[];
  helpers?: readonly unknown[];
  probe?(args: Record<string, unknown>, get: (url: string) => Promise<Record<string, unknown>>): Promise<string>;
  check(data: Record<string, unknown>, args: Record<string, unknown>): void;
};

export function groupMailPolicy(spec: ReadSpec): Policy {
  if (photoPolicy(spec)?.topic === "people.groups") return {
    ...groupMembershipProbe(spec.operationId),
    check(data) { validate(!Object.hasOwn(data, "error") && !Object.hasOwn(data, "@removed")); },
  };
  if (spec.op.startsWith("calendar.membership.")) return { ...groupMembershipProbe(spec.operationId), ...groupCalendarPolicy(spec) };
  const expected = [...selected, ...directoryReads, planner].find(candidate => candidate.op === spec.op);
  const { label: _label, description: _desc, example: _example, terms: _terms, topic, source: _source, ...wire } = spec;
  if (!expected || topic !== (expected === planner ? "tasks.planner" : "mail.groups") ||
      Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid group membership contract");
  }
  if (expected === producer) return {
    select: ["groupTypes"],
    check(data, args) {
      const size = args.limit ?? 5;
      validate(Array.isArray(data.value) && typeof size === "number" && data.value.length <= size);
      data.value = data.value.filter(unified);
    },
  };
  return {
    ...groupMembershipProbe(spec.operationId),
    ...(expected === directoryReads[0] && { select: ["groupTypes"] }),
    check(data, args) {
      if (expected === directoryReads[0]) {
        // This route returns a group, unlike the polymorphic directory lists.
        validate(data.id === args.groupId && Array.isArray(data.groupTypes) &&
          data.groupTypes.includes("Unified") && data.groupTypes.every(value => typeof value === "string") &&
          (!Object.hasOwn(data, "@odata.type") || data["@odata.type"] === "#microsoft.graph.group"));
      } else if (expected === directoryReads[1] || expected === directoryReads[2]) {
        const size = args.limit ?? 5;
        validate(Array.isArray(data.value) && typeof size === "number" && data.value.length <= size);
        // Exposure of service principals differs by version. These choices
        // return only directly listed users and make no inventory claim.
        data.value = data.value.filter(row => {
          validate(object(row) && typeof row["@odata.type"] === "string");
          return row["@odata.type"] === "#microsoft.graph.user";
        });
      }
    },
  };
}

export function groupMembershipProbe(consumer: string): Pick<Policy, "helpers" | "probe"> {
  return {
    helpers: [{ ...probe, consumer }],
    async probe(args, get) {
      const id = args.groupId;
      validate(typeof id === "string" && identifiers.guid.safeParse(id).success);
      // Cast and filter require a potentially stale index. Require positive
      // evidence on a bounded direct-membership page on each side of the read.
      const url = new URL("https://graph.microsoft.com/v1.0/me/memberOf");
      url.searchParams.set("$select", probe.select.join(","));
      url.searchParams.set("$top", String(probe.top));
      const data = await get(url.href);
      validate(Array.isArray(data.value) && data.value.length <= probe.top);
      const matches = data.value.filter(entry => object(entry) && entry.id === id);
      validate(matches.length === 1 && unified(matches[0]));
      return createHash("sha256").update(JSON.stringify([id, matches[0].groupTypes])).digest("base64url");
    },
  };
}
