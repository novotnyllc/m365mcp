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
import { programAccess, programPermissions } from "./program-policy.ts";
import { programLabels, readChoices } from "./read-choices.ts";

export type Selection = {
  reads: readonly ReadContract[];
  changes: readonly ChangeContract[];
  removal?: boolean;
  search?: boolean;
  programReads?: readonly ReadContract[];
};
export type Registration = ReturnType<typeof compileSelection>;

const programImpact = {
  en: "Programs can combine the supported reads you select, including ones you add later. They cannot change data or propose changes.",
  es: "Los programas pueden combinar las consultas que selecciones, incluidas las que añadas más adelante. No pueden cambiar datos ni proponer cambios.",
  ja: "選択した読み取り操作を組み合わせて実行できます。後から追加した操作も対象です。データの変更や変更の提案はできません。",
};

const listedFileImpact = {
  en: "Programs can combine reads of listed files you allow now or later. Exact-name lookups and their references are excluded. Programs cannot change data or propose changes.",
  es: "Los programas pueden combinar las lecturas de archivos de una lista que autorices ahora o más adelante. Se excluyen las búsquedas por nombre exacto y sus referencias. No pueden modificar datos ni proponer cambios.",
  ja: "プログラムは一覧から取得したファイルの読み取りを組み合わせられます。後から許可する読み取りも対象です。名前の完全一致検索やその参照は使えません。データの変更や変更の提案はできません。",
};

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
    individualChoice: {
      label: change.operation.label,
      impact: { en: change.guidance.consequence, es: translations.es.consequence, ja: translations.ja.consequence },
    },
  }));
  const readRights = readChoices(reads);
  const rights: readonly Right[] = Object.freeze([...mailRights, ...readRights,
    ...(removal ? [removalRight] : []), ...changeChoices]);
  const programReads = Object.freeze([...(selection.programReads ?? [])]);
  const allowedPrograms = programAccess(programReads, reads);
  const programRights = Object.freeze(programPermissions(programReads).map(right => {
    const label = programLabels(right);
    const impact = right.requiresRights?.includes("files.drive.root.children.list") ? listedFileImpact : programImpact;
    return Object.freeze({ ...right, label: label.en, description: impact.en,
      individualChoice: { label, impact } });
  }));
  const all = [...rights, ...programRights];
  if (new Set(all.map(r => r.id)).size !== all.length || reachable(all, "eligible").length !== all.length) {
    throw new Error("Duplicate or unreachable registration");
  }

  const delegatedScopes = Object.freeze([...new Set([...baseScopes, ...rights.flatMap(r => r.scopes)])]);
  // Reuse the consent text on operation details. The signature alone does
  // not explain provider ownership checks or what sharing policies allow.
  const disclosures = new Map(readRights.filter(({ readChoice: choice }) =>
    choice.topic === "calendar.availability" || choice.topic === "calendar.permissions" ||
    choice.section === "sharepoint.partPlacement").map(right => [right.id, right]));
  const options = [...reads, ...selected].map(contract => {
    const option = discoveryOption(contract);
    const right = disclosures.get(contract.right.id);
    if (right) {
      const description = (locale: string) => describeChoice(right, locale).description;
      option.disclosure = { en: description("en"), es: description("es"), ja: description("ja") };
    }
    return option;
  });
  if (removal) {
    const label = (locale: string) => describeChoice(removalRight, locale).label;
    options.push({ right: removalRight, labels: { en: label("en"), es: label("es"), ja: label("ja") },
      terms: "", actions: [] });
  }
  for (const right of programRights) {
    options.push({ right, labels: right.individualChoice.label, terms: "javascript js", actions: [] });
  }
  const searchEnabled = selection.search === true;
  const discovery = createWorkloadDiscovery(options, searchEnabled ? grant => searchOperation(grant, reads) : undefined,
    (grant, op) => allowedPrograms(grant).has(op));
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
    rights, delegatedScopes, reads, changes, discovery, programReads, programRights, allowedPrograms,
    search: searchEnabled ? (grant: Grant, reader: Pick<MailReader, "read">, store: CursorStore, args: unknown, signal: AbortSignal) =>
      search(grant, reader, reads, store, args, signal) : undefined,
    canRead: (grant: Grant, op: string) => available(grant, readIds, op),
    canPropose: (grant: Grant, op?: string) => available(grant, changeIds, op),
  });
}
