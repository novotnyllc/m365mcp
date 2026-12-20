import { defineRead, type ReadContract } from "../contracts.ts";
import { groupDirectorySpecs, groupMailSpecs } from "../group-mail.ts";

type Choice = [en: string, es: string, ja: string, description: string];
const choices: Record<string, Choice> = {
  memberships: ["List my Microsoft 365 groups", "Ver mis grupos de Microsoft 365", "所属する Microsoft 365 グループの一覧",
    "List names of Microsoft 365 groups you belong to directly. Microsoft requires broader permission to read group memberships."],
  summary: ["Check a group’s name and visibility", "Consultar el nombre y la visibilidad de un grupo", "グループの名前と公開範囲を確認",
    "Check the current name and visibility of a Microsoft 365 group you belong to directly."],
  members: ["List user members of one group", "Ver usuarios miembros de un grupo", "グループのユーザーメンバー一覧",
    "List visible names of direct user members in a group you belong to. Excludes service principals. Some names may be unavailable."],
  owners: ["List user owners of one group", "Ver usuarios propietarios de un grupo", "グループのユーザー所有者一覧",
    "List visible names of user owners in a group you belong to. Excludes service principals. Some groups have no available owners."],
  conversations: ["List group conversations", "Ver conversaciones del grupo", "グループの会話一覧",
    "List conversation topics, delivery times and attachment indicators in a group you belong to."],
  threads: ["List group threads", "Ver hilos del grupo", "グループのスレッド一覧",
    "List thread topics, delivery times and attachment indicators across a group you belong to."],
  thread: ["Check a group thread", "Consultar un hilo del grupo", "グループのスレッドを確認",
    "Check the topic, latest delivery time, attachment and lock status of one listed group thread."],
  posts: ["List posts in a group thread", "Ver publicaciones de un hilo del grupo", "グループのスレッドの投稿一覧",
    "List post times and attachment indicators for one group thread. Post text and participants stay private."],
  post: ["Check a group post", "Consultar una publicación del grupo", "グループの投稿を確認",
    "Read the dates, categories and attachment indicator of one listed group post."],
  attachments: ["List attachments on a group post", "Ver adjuntos de una publicación del grupo", "グループ投稿の添付一覧",
    "List attachment names, types, sizes and inline status for one group post. File contents stay private."],
  conversationThreads: ["List threads in a group conversation", "Ver hilos de una conversación del grupo", "グループの会話内のスレッド一覧",
    "List thread topics, latest delivery times and attachment indicators within one selected group conversation."],
  conversationThread: ["Check a thread in a group conversation", "Consultar un hilo de una conversación del grupo", "グループの会話内のスレッドを確認",
    "Check one thread’s topic, latest delivery time, attachment and lock status within a selected group conversation."],
  conversationPosts: ["List posts in a group conversation thread", "Ver publicaciones de un hilo de conversación del grupo", "グループの会話内のスレッドの投稿一覧",
    "List post times and attachment indicators within one thread of a selected group conversation."],
  conversationPost: ["Check a post in a group conversation", "Consultar una publicación de una conversación del grupo", "グループの会話内の投稿を確認",
    "Read the dates, categories and attachment indicator of one post within a selected group conversation and thread."],
  conversationAttachments: ["List attachments on a group conversation post", "Ver adjuntos de una publicación de conversación del grupo", "グループの会話内の投稿の添付一覧",
    "List attachment names, types, sizes and inline status for a post within a selected group conversation and thread."],
};

const [membership, ...remaining] = groupMailSpecs();
const directory = groupDirectorySpecs();
function compile(spec: typeof membership | typeof remaining[number] | typeof directory[number]) {
  const choice = choices[spec.op.slice("mail.groups.".length)];
  if (!choice) throw new Error("Missing group mail choice");
  const [en, es, ja, description] = choice;
  const example: Record<string, unknown> = {};
  if ("args" in spec) for (const key of Object.keys(spec.args)) {
    example[key] = key === "groupId" ? "11111111-1111-4111-8111-111111111111" : key;
  }
  if (spec.paging === "page" && !("skipTop" in spec && spec.skipTop)) example.limit = 5;
  return defineRead({
    ...spec, topic: "mail.groups", source: spec.scope === membership.scope ? "Directory" : "Outlook",
    label: { en, es, ja }, description, terms: [en, es, ja].join(" "), example,
  });
}

export const groupMembership = compile(membership);
export const groupMailReads: readonly ReadContract[] = Object.freeze(remaining.map(compile));
export const groupDirectoryReads: readonly ReadContract[] = Object.freeze(directory.map(compile));
