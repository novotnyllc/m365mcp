import { isChangeContract, type ChangeContract } from "./change.ts";
import type { EffectPlan } from "./effects.ts";
import { GraphError, rights as readRights } from "./mail.ts";
import { effectRights, mailEffect } from "./mail-effects.ts";
import type { GraphGrant, MailReader } from "./transport.ts";

// Catalog evidence is independent of the explicit runtime selection.
export const extraChanges: readonly ChangeContract[] = [];

export function effectRegistry(selected: readonly ChangeContract[]) {
  const changes = new Map<string, ChangeContract>();
  for (const change of selected) {
    if (!isChangeContract(change)) throw new Error("Uncompiled change");
    const { operation, right, transport } = change;
    if (right.id !== operation.op || right.id !== operation.right || right.id !== transport.authority ||
        right.effect !== "write" || changes.has(right.id) ||
        [...readRights, ...effectRights].some(item => item.id === right.id)) throw new Error("Invalid change registration");
    changes.set(right.id, change);
  }

  return (grant: GraphGrant, op: string, args: unknown, reader: MailReader): EffectPlan => {
    const change = changes.get(op);
    if (change) return change.plan(grant, args, reader);
    if (effectRights.some(right => right.id === op)) return mailEffect(grant, op, args, reader);
    throw new GraphError("unavailable");
  };
}
