import { reachable, type Grant, type Right } from "@m365mcp/broker/src/grants.ts";
import { baseScopes, rights as mailRights } from "@m365mcp/graph/src/catalog.ts";
import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { ReadContract } from "@m365mcp/graph/src/contracts.ts";
import { effectRegistry } from "@m365mcp/graph/src/effect-registry.ts";
import { removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { search, searchOperation } from "@m365mcp/graph/src/search.ts";
import type { CursorStore, MailReader } from "@m365mcp/graph/src/transport.ts";
import { approvedChange } from "./approval-registrations.ts";
import { describeChoice } from "./consent.ts";
import { createWorkloadDiscovery, discoveryOption } from "./discovery.ts";
import { readChoices } from "./read-choices.ts";

export type Selection = {
  reads: readonly ReadContract[];
  changes: readonly ChangeContract[];
  removal?: boolean;
  search?: boolean;
};
export type Registration = ReturnType<typeof compileSelection>;

// Offline preflight. Only exact reviewed instances can be selected. Production
// does not import this module or derive a selection from policy or a request.
export function compileSelection(selection: Selection) {
  const reads = Object.freeze([...selection.reads]);
  const selected = [...selection.changes];
  if (reads.some(read => !extraReads.includes(read)) ||
      selected.some(change => !extraChanges.includes(change) || change.right.id === "mail.folders.markRead")) {
    throw new Error("Unreviewed registration");
  }

  const removal = selected.some(change => change.requiresRights.some(id => id === removalRight.id));
  if (removal !== (selection.removal === true)) throw new Error("Removal prerequisite mismatch");
  const changes = Object.freeze(selected.map(approvedChange));
  effectRegistry(selected);
  const changeChoices = changes.map(({ change, translations }) => Object.freeze({
    ...change.right,
    changeChoice: {
      label: change.operation.label,
      impact: { en: change.guidance.consequence, es: translations.es.consequence, ja: translations.ja.consequence },
    },
  }));
  const rights: readonly Right[] = Object.freeze([...mailRights, ...readChoices(reads),
    ...(removal ? [removalRight] : []), ...changeChoices]);
  if (new Set(rights.map(r => r.id)).size !== rights.length || reachable(rights, "eligible").length !== rights.length) {
    throw new Error("Duplicate or unreachable registration");
  }

  const delegatedScopes = Object.freeze([...new Set([...baseScopes, ...rights.flatMap(r => r.scopes)])]);
  const options = [...reads, ...selected].map(contract => discoveryOption(contract));
  if (removal) {
    const label = (locale: string) => describeChoice(removalRight, locale).label;
    options.push({ right: removalRight, labels: { en: label("en"), es: label("es"), ja: label("ja") },
      terms: "", actions: [] });
  }
  const searchEnabled = selection.search === true;
  const discovery = createWorkloadDiscovery(options, searchEnabled ? grant => searchOperation(grant, reads) : undefined);
  const readIds = new Set(reads.map(contract => contract.right.id));
  const changeIds = new Set(selected.map(contract => contract.right.id));
  const byId = new Map(rights.map(r => [r.id, r]));
  function available(grant: Grant, ids: ReadonlySet<string>, op?: string) {
    if (!ids.size || (op && !ids.has(op))) return false;
    const effective = grant.rights.flatMap(actual => {
      const expected = byId.get(actual.id);
      return expected && expected.effect === actual.effect && expected.revision === actual.revision &&
        expected.mode === actual.mode && expected.limits === actual.limits &&
        expected.scopes.length === actual.scopes.length && expected.scopes.every(scope => actual.scopes.includes(scope))
        ? [expected] : [];
    });
    return reachable(effective, "selected").some(r => ids.has(r.id) && (!op || op === r.id));
  }
  return Object.freeze({
    rights, delegatedScopes, reads, changes, discovery,
    search: searchEnabled ? (grant: Grant, reader: Pick<MailReader, "read">, store: CursorStore, args: unknown, signal: AbortSignal) =>
      search(grant, reader, reads, store, args, signal) : undefined,
    canRead: (grant: Grant, op: string) => available(grant, readIds, op),
    canPropose: (grant: Grant, op?: string) => available(grant, changeIds, op),
  });
}
