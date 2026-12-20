import { isChangeContract, type ChangeContract } from "./change.ts";
import type { EffectPlan } from "./effects.ts";
import { GraphError, operations as reads, rights as readRights } from "./mail.ts";
import { effectRights, mailEffect } from "./mail-effects.ts";
import type { GraphGrant, MailReader } from "./transport.ts";

const reserved = new Set(["mail.programs", ...reads.map(item => item.op),
  ...readRights.map(right => right.id), ...effectRights.map(right => right.id)]);
const sends = new Set([
  "mail.unsubscribe", "calendar.invite", "calendar.rescheduleMeeting", "calendar.cancel",
  "calendar.accept", "calendar.tentativelyAccept", "calendar.decline",
  "calendar.named.invite", "calendar.named.rescheduleMeeting", "calendar.named.cancel",
  "calendar.named.accept", "calendar.named.tentativelyAccept", "calendar.named.decline",
]);
const compiledMail = new Set([
  "mail.createReplyAll", "mail.createForward", "mail.recall", "mail.unsubscribe", "mail.folders.markRead",
  "mail.copy", "mail.folders.categorize", "mail.folders.flag", "mail.rules.createCategory",
  "mail.folders.create", "mail.folders.createChild", "mail.folders.rename",
  "mail.categories.create", "mail.categories.recolor", "mail.notes.rename", "mail.messages.organize", "mail.rules.disable",
]);

export function effectRegistry(selected: readonly ChangeContract[]) {
  const changes = new Map<string, ChangeContract>();
  for (const change of selected) {
    if (!isChangeContract(change)) throw new Error("Uncompiled change");
    const { operation, right, transport } = change;
    if (right.id !== operation.op || right.id !== operation.right || right.id !== transport.authority ||
        right.effect !== (sends.has(right.id) ? "send" : "write") ||
        operation.effect !== right.effect || transport.effect !== right.effect ||
        reserved.has(right.id) || changes.has(right.id) ||
        (right.id.startsWith("mail.") && !compiledMail.has(right.id))) {
      throw new Error("Invalid change registration");
    }
    changes.set(right.id, change);
  }

  return (grant: GraphGrant, op: string, args: unknown, reader: MailReader): EffectPlan => {
    const change = changes.get(op);
    if (change) return change.plan(grant, args, reader);
    if (effectRights.some(right => right.id === op)) return mailEffect(grant, op, args, reader);
    throw new GraphError("unavailable");
  };
}
