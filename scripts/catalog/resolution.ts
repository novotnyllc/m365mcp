import { vocabularyChecks, vocabularyPair, vocabularySources } from "./areas/sharepoint-vocabulary.proofs.ts";
import { filingPair, verifyFilingPair } from "./resolution-mail-filing.ts";
import { placementHelper, siteNavigationPair, siteNavigationPairs } from "./areas/sharepoint-navigation.proofs.ts";
import { siteBranches, siteBranchPair } from "./resolution-site-branches.ts";
import { driveWorkbookProof } from "./resolution-drive-workbook.ts";
import { driveCalculation, drivePage } from "./resolution-drive-calculators.ts";
import { draftAction, draftIdentity, identityLookup } from "./resolution-mail-drafts.ts";
import { libraryAnchors, libraryPair, libraryRoot } from "./resolution-libraries.ts";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { isChangeContract } from "../../packages/graph/src/change.ts";
import { isReadContract } from "../../packages/graph/src/contracts.ts";
import { operations, rights } from "../../packages/graph/src/mail.ts";
import { effectRights, removalRight } from "../../packages/graph/src/mail-effect-contracts.ts";
import { ownChats, ownRecent, workPlans } from "./provenance-self.ts";
import { scalarFunction } from "./provenance-functions.ts";
import { membershipEvidence } from "./resolution-membership.ts";
import { profilePair, profilePairs } from "./resolution-profile.ts";
import { peerEvidence } from "./resolution-peer.ts";
import { delegatedMessage, directory, directoryPair, previewPair, sharedMailEvidence } from "./resolution-shared-mail.ts";
import { notebookPair, notebooks } from "./resolution-notebooks.ts";
import { itemSource, titlePair } from "./resolution-content.ts";
import { calendarPairs } from "./resolution-calendar.ts";
import { mentions, teamRoster, teamRosterPair } from "./resolution-teams.ts";
import { eventRolePairs, rolePath } from "./resolution-roles.ts";
import { mediaEvidence, stream, transcript } from "./resolution-media.ts";
import { documentSiblings, documentSources } from "./resolution-documents.ts";
import { copyLookup } from "./resolution-copy.ts";
import { actionProof } from "./resolution-actions.ts";
import { eligibility } from "./eligibility.ts";
import { verifyWorkbookChain, workbookEvidence, workbookTemplate } from "./resolution-workbook.ts";
import type { families, Source, Evidence } from "./families.ts";

type Comparison = {
  target: string; effect: string; authority: string; projection: string; paging: string; preconditions: string;
};
export type Candidate = Comparison & {
  version: "v1.0" | "beta"; method: string; path: string; scope: string; documentation: string;
};
export type Transport = Candidate & { id: string; operationId: string; sideEffectFree?: string };
export type PreflightProof = Candidate & { sourceId: string; transportId: string; consumer: string; reason: string };
export type ChangeTransport = Transport & {
  role: "change"; preflights: readonly (Transport & { role: "preflight"; consumer: string })[];
};
export type SiblingProof = Candidate & {
  kind: "selected" | "omission"; sourceId: string; transportId: string; reason: string;
  familyEffect?: string; preflights?: readonly PreflightProof[];
};
export type Resolution = { sourceId: string; reason: string } & (
  | (Candidate & { kind: "selected" | "alternate" | "alias" | "omission" | "twin" | "reuse"; transportId: string;
      familyEffect?: string; preflights?: readonly PreflightProof[]; siblings?: readonly SiblingProof[] })
  | { kind: "excluded"; evidence: string }
);
type Groups = ReturnType<typeof families>;
type Group = Groups[number];
type Binding = { group: Group; source: Source };
type Decision = {
  sourceId: string; transportId?: string; reason?: string; evidence?: string;
  preflights?: readonly string[]; siblings?: readonly string[];
} & ({ kind: Resolution["kind"] | "pending" } | {
  // A bounded field of a reviewed read. This cannot select a raw route.
  kind: "projection"; transportId: string; evidence: string; reason: string;
  projection: { source: string; field: string; issuer: string; scope: string; paging: "single"; effect: "read" };
});
function text(value: unknown): value is string {
  return typeof value === "string" && value.length > 0 && value.trim() === value;
}

const fixedNames = [removalRight.id, ...operations.map(op => op.op), ...rights.map(r => r.id), ...effectRights.map(r => r.id)];

export function trustedReads(entries: readonly unknown[]) {
  const reserved = new Set(fixedNames);
  return entries.map(entry => {
    assert(isReadContract(entry), "untrusted read contract");
    const { transport, right, operation } = entry;
    assert(!reserved.has(operation.op), "reserved or duplicate read authority");
    reserved.add(operation.op);
    assert(transport.effect === "read" && operation.effect === "read" && right.effect === "read", "expected a registered read");
    assert(transport.id === operation.op && operation.right === right.id && right.id === transport.authority &&
      right.id === transport.id, "mismatched registered authority");
    assert.deepEqual(right.scopes, [transport.scope], "mismatched registered scope");
    assert.equal(right.limits, createHash("sha256").update(JSON.stringify(transport)).digest("base64url"),
      "transport drift from registered limits");
    return transport;
  });
}

export function trustedChanges(entries: readonly unknown[], reads: readonly Transport[]): ChangeTransport[] {
  const reserved = new Set([...fixedNames, ...reads.map(read => read.id)]);
  return entries.map(entry => {
    assert(isChangeContract(entry), "untrusted change contract");
    const { transport, right, operation, guidance, preflights } = entry;
    assert(transport.role === "change" && (transport.effect === "write" || transport.effect === "send") &&
      operation.effect === transport.effect && right.effect === transport.effect, "expected a registered change");
    assert(transport.id === operation.op && operation.right === right.id && right.id === transport.authority &&
      right.id === transport.id, "mismatched change authority");
    for (const { id } of [transport, ...preflights]) {
      assert(!reserved.has(id), "reserved or duplicate change authority");
      reserved.add(id);
    }
    assert.deepEqual(right.scopes, [transport.scope], "mismatched change scope");
    assert.deepEqual(JSON.parse(transport.preconditions).preflights, preflights, "preflight binding drift");
    assert.deepEqual(JSON.parse(transport.preconditions).requiresRights ?? [], entry.requiresRights, "prerequisite drift");
    assert.equal(entry.requiresProof, preflights.length > 0, "inconsistent preflight requirement");
    const limits = JSON.stringify([1, transport, guidance, operation.label.en]);
    assert.equal(right.limits, createHash("sha256").update(limits).digest("base64url"), "change limits drift");
    return { ...transport, preflights };
  });
}

// Only apply this closure check to the complete offline registry. A consumer
// needs every named right and a reachable, type-matched issuer for each input.
// Recursive navigation is valid when an independent producer seeds the chain.
export function verifyPrerequisites(transports: readonly Transport[]) {
  const reached = new Set<string>([removalRight.id, ...rights.map(r => r.id), ...effectRights.map(r => r.id)]);
  const inputs = transports.map(t => {
    const { requiresRights = [], consumes, destination, occurrence, produces } = JSON.parse(t.preconditions);
    const required: string[] = requiresRights;
    const rules: { kind: string; from: string[] }[] = [consumes, destination, occurrence].flatMap(group =>
      Object.values<{ kind: string; from: string[] }>(group ?? {}));
    assert(Array.isArray(required) && required.every(text) && new Set(required).size === required.length,
      "invalid right dependencies");
    return { id: t.id, required, rules, output: produces?.kind };
  });
  const outputs = new Map(inputs.map(entry => [entry.id, entry.output]));
  for (const { id, rules } of inputs) {
    for (const rule of rules) {
      assert(text(rule.kind) && Array.isArray(rule.from) && rule.from.length &&
        rule.from.every(name => outputs.get(name) === rule.kind), "missing or incompatible producer for " + id);
    }
  }
  let previous;
  do {
    previous = reached.size;
    for (const { id, required, rules } of inputs) {
      if (required.every(name => reached.has(name)) && rules.every(rule => rule.from.some(name => reached.has(name)))) {
        reached.add(id);
      }
    }
  } while (previous < reached.size);
  for (const { id } of inputs) assert(reached.has(id), "unreachable prerequisite for " + id);
}

function matchesPage(source: Source, page: string) {
  return source.kind === "operation" ? source.documentation.includes(page) : source.documentation === page;
}

function validateCandidate(source: Source, candidate: Candidate, pages: ReadonlyMap<string, readonly string[]>) {
  const { version, method, path, documentation, scope } = candidate;
  assert((version === "v1.0" || version === "beta") && source.version === version &&
    text(method) && method === source.method && text(path) && path === source.path, "source route mismatch");
  assert(candidate.target === path.split("/")[1], "source target mismatch");
  assert(text(documentation) && matchesPage(source, documentation), "unrelated documentation");
  const page = version + ":api/" + documentation + ".md";
  const scopes = documentation === "workbook" && source.kind === "operation" ? pages.get(drivePage(source.id)) :
    source.id.startsWith("v1.0:resources/workbook.md#") ||
    source.id.startsWith("v1.0:concepts/outlook-get-shared-contacts-folders.md#") ||
    source.id.startsWith("v1.0:concepts/outlook-share-messages-folders.md#") ? pages.get(source.id) :
    pages.get(page + "#" + source.id) ?? pages.get(page);
  assert(text(scope) && source.scopes.includes(scope) && scopes?.includes(scope), "missing delegated scope on cited page");
}

function compare(source: Source, proof: Candidate, transport: Transport) {
  for (const key of ["method", "scope", "target", "effect", "authority", "projection", "paging", "preconditions"] as const) {
    assert(text(proof[key]) && proof[key] === transport[key], "mismatched " + key + " for " + source.id);
  }
}

function checkRoute(source: Source, transport: Transport, template?: string) {
  // Documentation templates omit placeholder names. Keep every literal and the full selector.
  const path = rolePath(source, transport) ??
    (source.kind === "documentation" ? template ?? transport.path.replace(/\{[\w-]+\}/g, "{}") : transport.path);
  assert(transport.operationId === (source.kind === "operation" ? source.operationId : source.id) &&
    transport.version === source.version && path === source.path && transport.method === source.method,
  "transport route mismatch");
}

// The change compiler pins each body, document and location. Keep the cited
// minimum GET permission distinct from the sole write right on that contract.
const mailbox = new Map<string, [string, string, string | null]>([
  ["v1.0:me.CreateMailFolders", ["mail.folders.create", "Mail.ReadWrite", null]],
  ["v1.0:me.outlook.CreateMasterCategories", ["mail.categories.create", "MailboxSettings.ReadWrite", null]],
  ["beta:me.mailFolders.CreateChildFolders", ["mail.folders.createChild", "Mail.ReadWrite", "Mail.ReadWrite"]],
  ["beta:me.UpdateMailFolders", ["mail.folders.rename", "Mail.ReadWrite", "Mail.ReadWrite"]],
  ["v1.0:me.UpdateNotes", ["mail.notes.rename", "ShortNotes.ReadWrite", "ShortNotes.ReadWrite"]],
  ["beta:me.UpdateMessages", ["mail.messages.organize", "Mail.ReadWrite", "Mail.Read"]],
  ["v1.0:me.outlook.UpdateMasterCategories", ["mail.categories.recolor", "MailboxSettings.ReadWrite", "MailboxSettings.Read"]],
]);

const routine = new Map([
  ["POST", ["create", "create or assign"]],
  ["PATCH", ["update", "edit or complete", "edit, complete, move or reassign"]],
  ["DELETE", ["delete"]],
]);

function verifyBinding(binding: Binding, proof: Exclude<Resolution, { kind: "excluded" }>,
  transport: Transport | ChangeTransport, anchor: Binding) {
  const { source, group } = binding;
  compare(source, proof, transport);
  const action = "role" in transport ? actionProof(transport) : undefined;
  if (action) {
    assert(action.topic === group.topic && action.effect === group.effect && proof.familyEffect === group.effect &&
      source.id === action.sourceId && proof.sourceId === anchor.source.id, "unreviewed action source");
  } else if (transport.effect === "write") {
    const rename = source.id === "v1.0:planner.UpdatePlans" && proof.method === "PATCH" && group.effect === "rename";
    if (rename) {
      const { fields, guard, fixed } = JSON.parse(transport.preconditions);
      assert.deepEqual(fields, ["title"], "only a title rename is reviewed");
      assert(fixed === undefined && guard === "etag" && proof.scope === "Tasks.ReadWrite" && proof.documentation === "plannerplan-update",
        "unverified Planner rename");
    }
    const mail = mailbox.get(source.id);
    const eligible = group.topic === "Mail"
      ? mail && group.effect === "write" && mail[0] === transport.id && mail[1] === transport.scope
      : rename || routine.get(proof.method)?.includes(group.effect);
    assert(proof.familyEffect === group.effect && eligible,
      "unreviewed change effect");
  } else {
    const recording = source.id === transcript && group.effect === "read recorded content" &&
      JSON.parse(transport.preconditions).binary === "transcript" && proof.kind === "selected";
    const effect = driveCalculation(transport)
      ? group.topic === "Excel" && group.effect === "calculate" &&
        (proof.kind === "selected" || (proof.kind === "alternate" && source.kind === "operation" && source.version === "beta" &&
          source.operationId === transport.operationId && proof.documentation === transport.documentation))
      : scalarFunction(transport)
      ? group.topic === "Excel" && group.effect === "calculate" && proof.kind === "omission"
      : recording || group.effect === "read";
    assert(proof.familyEffect === undefined && effect && transport.effect === "read",
      "source effect mismatch");
  }
  for (const key of ["topic", "task", "target", "effect"] as const) {
    assert(group[key] === anchor.group[key], "different family " + key);
  }
  const original = anchor.source;
  if (proof.kind === "alternate") {
    assert(source.kind === original.kind && source.version !== original.version && source.path === original.path &&
      (source.kind === "operation" || source.documentation === original.documentation), "invalid alternate");
  } else if (proof.kind === "twin") {
    assert(source.kind === "documentation" && original.kind === "documentation" && source.version === original.version &&
      source.path === original.path && source.documentation !== original.documentation, "invalid documentation twin");
  } else if (proof.kind === "alias") {
    assert(source.kind === "operation" && original.kind === "operation" && source.version === original.version &&
      source.path !== original.path && source.grouped.includes(original.path) && original.grouped.includes(source.path) &&
      source.body === original.body && source.selector === original.selector, "invalid navigation alias");
    assert.deepEqual(source.parameters.toSorted(), original.parameters.toSorted(), "different navigation parameters");
  } else {
    const kind = source.kind === "documentation" ? "omission" : source.id === folderPreflight ? "reuse" : "selected";
    assert(proof.kind === kind &&
      source.id === original.id && transport.documentation === proof.documentation, "invalid primary selection");
  }
}

// Distinct rights for disjoint fields on a single wire operation. Never
// multiply inventory rows or use the primary right for the second action.
const taskEdits = new Map([
  ["v1.0:planner.UpdateBuckets", ["name", "position"]],
  ["v1.0:planner.tasks.UpdateDetails", ["title", "isChecked"]],
  ["v1.0:planner.UpdateTasks", ["title", "percentComplete"]],
  ["v1.0:me.todo.lists.UpdateTasks", ["title", "status"]],
  ["v1.0:me.todo.lists.tasks.UpdateChecklistItems", ["displayName", "isChecked"]],
]);

function checkSibling(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  const pair = taskEdits.get(first.sourceId);
  assert(pair && first.kind === "selected" && first.method === "PATCH" && first.effect === "write" &&
    first.scope === "Tasks.ReadWrite" && second.sourceId === first.sourceId && second.kind === first.kind &&
    second.documentation === first.documentation && second.scope === first.scope &&
    first.transportId !== second.transportId && first.authority !== second.authority &&
    !("siblings" in second) && text(second.reason), "invalid sibling authorization");
  const a = JSON.parse(first.preconditions);
  const b = JSON.parse(second.preconditions);
  assert.deepEqual(a.fields, [pair[0]], "unreviewed primary field");
  assert.equal(a.fixed, undefined, "unexpected primary fixed field");
  if (pair[1] === "isChecked" || pair[1] === "position") {
    assert.deepEqual(b.fields, [pair[1]], "overlapping or unreviewed sibling field");
    assert.equal(b.fixed, undefined, "unexpected sibling fixed field");
  } else {
    assert.deepEqual(b.fields, [], "completion cannot accept dynamic fields");
    assert.deepEqual(b.fixed, pair[1] === "status" ? { status: "completed" } : { percentComplete: 100 },
      "unverified completion value");
  }
  const plannerStep = first.sourceId === "v1.0:planner.tasks.UpdateDetails";
  if (plannerStep) {
    assert(first.transportId === "tasks.planner.addStep" && second.transportId === "tasks.planner.checkStep" &&
      a.status === 204 && b.status === 200 && b.plannerAction === "checkStep" && b.prefer === "return=representation" &&
      first.preflights?.[1]?.sourceId === "v1.0:planner.tasks.GetDetails" &&
      second.preflights?.[1]?.sourceId === "v1.0:planner.tasks.GetDetails", "unreviewed checklist change");
  } else if (first.sourceId === "v1.0:planner.UpdateBuckets") {
    assert(first.transportId === "tasks.planner.renameBucket" && second.transportId === "tasks.planner.moveBucket" &&
      a.status === 204 && b.status === 200 && b.plannerAction === "moveBucket" && b.prefer === "return=representation" &&
      first.preflights?.[0]?.sourceId === "v1.0:planner.GetBuckets" &&
      second.preflights?.[1]?.sourceId === "v1.0:planner.GetBuckets", "unreviewed bucket order");
  } else assert.equal(a.status, b.status, "sibling target or guard mismatch");
  for (const key of ["ids", "consumes", "guard"]) {
    assert.deepEqual(a[key], b[key], "sibling target or guard mismatch");
  }
  assert(first.preflights?.[0]?.sourceId === second.preflights?.[0]?.sourceId, "different sibling preflight target");
}

const folderPreflight = "v1.0:me.GetMailFolders";

// Only the trusted registry supplies transport identities. A source decision cannot mint a route.
export function resolveSources(groups: Groups, pages: ReadonlyMap<string, readonly string[]>,
  transports: readonly (Transport | ChangeTransport)[], byTopic: ReadonlyMap<string, readonly Resolution[]>, auxiliary: readonly Source[] = []) {
  const members = new Map<string, Binding>();
  const decisions = new Map<string, Decision>();
  for (const group of groups) {
    for (const { source, reason, evidence } of group.members) {
      assert(!members.has(source.id) && source.topic === group.topic, "duplicate or misplaced source");
      members.set(source.id, { group, source });
      if (group.status === "excluded") {
        assert(text(reason) && text(evidence), "missing family exclusion evidence");
        decisions.set(source.id, { sourceId: source.id, kind: "excluded", reason, evidence });
      }
    }
  }
  // The locked move preflight has no independent read authority. A separate read
  // must re-prove its delegated scope and contract, outside the pending-source pin.
  for (const proof of byTopic.get("Mail") ?? []) {
    if (proof.kind !== "reuse") continue;
    const source = auxiliary.find(s => s.id === proof.sourceId);
    assert(source && source.id === folderPreflight && source.kind === "operation" &&
      source.topic === "Mail" && source.operationId === "me.GetMailFolders" &&
      source.version === "v1.0" && source.method === "GET" && source.path === "/me/mailFolders/{mailFolder-id}" &&
      proof.documentation === "mailfolder-get" && proof.scope === "Mail.Read" && proof.authority !== "mail.move" &&
      proof.paging === "single" && !members.has(source.id), "invalid auxiliary reuse");
    members.set(source.id, { source, group: {
      topic: "Mail", task: "read mail folder", target: "own mailbox", effect: "read", status: "review", members: [],
    } });
  }
  const registry = new Map<string, { transport: Transport | ChangeTransport; anchor: Binding }>();
  const byId = new Map(transports.map(t => [t.id, t]));
  const anchors = new Set<string>();
  const helpers = new Map<string, string[]>();
  for (const transport of transports) {
    assert(text(transport.id) && text(transport.operationId) && !registry.has(transport.id), "duplicate or missing transport id");
    const anchor = members.get(transport.version + ":" + transport.operationId) ?? members.get(transport.operationId);
    assert(anchor && anchor.group.status === "review", "untrusted or excluded transport source");
    const { source } = anchor;
    checkRoute(source, transport, workbookTemplate(transport, byId));
    const shared = sharedMailEvidence(transport, source, byId, id => members.get(id), pages);
    const vocabulary = vocabularyChecks(transport, byId);
    if (vocabulary) helpers.set(source.id, vocabulary);
    const placement = placementHelper(transport, byId);
    if (placement) {
      helpers.set(source.id, [placement]);
      helpers.set(source.id.replace(/^v1\.0:/, "beta:"), [placement.replace(/^v1\.0:/, "beta:")]);
    }
    const membership = membershipEvidence(transport, source, byId, id => members.get(id), pages);
    if (membership?.length) helpers.set(source.id, [...new Set([...(helpers.get(source.id) ?? []), ...membership])]);
    const peer = peerEvidence(transport, source, byId, id => members.get(id), pages);
    if (peer) helpers.set(source.id, peer);
    if (shared) helpers.set(source.id, shared);
    const media = mediaEvidence(transport, source, byId, id => members.get(id), pages);
    if (media) helpers.set(source.id, media);
    const ids = workbookEvidence(transport, source.topic, id => members.get(id), pages);
    if (ids) {
      verifyWorkbookChain(transport, byId);
      if (transport.effect === "write") verifyWorkbookChain(transport, byId, "fileEvidence");
      helpers.set(source.id, ids);
    }
    assert("role" in transport ? transport.role === "change" && (transport.effect === "write" || transport.effect === "send") :
      transport.effect === "read", "invalid primary role");
    assert(!anchors.has(source.id) || filingPair(source.id) || vocabularySources.has(source.id) || siteBranches.has(source.id) || siteNavigationPairs.has(source.id) || libraryAnchors.has(source.id) || taskEdits.has(source.id) || documentSources.has(source.id) || source.id === stream ||
      source.id === delegatedMessage || source.id === directory || source.id === itemSource || notebooks.has(source.id) || calendarPairs.has(source.id) || mentions.has(source.id) ||
      source.id === teamRoster || profilePairs.has(source.id) || eventRolePairs.has(source.id), "overlapping transport selections");
    anchors.add(source.id);
    registry.set(transport.id, { transport, anchor });
  }
  function validateSelection(binding: Binding, proof: Exclude<Resolution, { kind: "excluded" }>) {
    const entry = registry.get(proof.transportId);
    assert(entry, "unregistered transport");
    validateCandidate(binding.source, proof, pages);
    if (proof.kind === "alias" && proof.target === "users" && entry.transport.target === "me") {
      const chats = proof.sourceId === proof.version + ":" + ownChats.user;
      const recent = proof.sourceId === proof.version + ":" + ownRecent.user;
      const topic = recent ? "OneNote" : chats ? "Teams" : "Calendar";
      const row = recent ? ownRecent : chats ? ownChats : workPlans.find(plan => proof.sourceId === proof.version + ":" + plan.user);
      const canonical = byTopic.get(topic)?.find(candidate => candidate.sourceId === proof.version + ":" + row?.own);
      const { transport, anchor } = entry;
      const args = JSON.parse(transport.preconditions);
      assert(row && canonical && canonical.kind === (proof.version === "v1.0" ? "selected" : "alternate") &&
        canonical.transportId === row.authority && canonical.documentation === row.slug &&
        proof.transportId === row.authority && proof.scope === row.scope && proof.documentation === row.slug &&
        pages.get(proof.version + ":api/" + row.slug + ".md#self:" + proof.sourceId)?.includes(row.scope) &&
        proof.path === row.alias && transport.path === row.path && transport.operationId === row.own &&
        transport.version === "v1.0" && transport.method === "GET" && transport.effect === "read" &&
        !args.ids && !args.consumes && !proof.familyEffect && !proof.siblings && !proof.preflights &&
        binding.group.topic === topic && anchor.group.topic === topic &&
        binding.group.target === (recent ? "OneNote of user by ID" : chats ? "selected user / chats" : "specified user mailbox") &&
        anchor.group.target === (recent ? "own OneNote" : chats ? "signed-in user / chats" : "signed-in mailbox") && binding.group.task === anchor.group.task &&
        binding.group.effect === "read", "unverified signed-in selector alias");
      if (recent) {
        assert(transport.paging === "page" && transport.scope === ownRecent.scope);
        assert.deepEqual(JSON.parse(transport.projection), { displayName: "string" });
        assert.deepEqual(args, { args: { includePersonalNotebooks: "boolean" }, skipSelect: true,
          noteLocation: { expand: [], recent: true }, pagingKey: "$skip" });
      } else if (chats) {
        assert(transport.paging === "page" && transport.scope === ownChats.scope);
        assert.deepEqual(JSON.parse(transport.projection), { id: "teamsChatId", chatType: "string",
          lastUpdatedDateTime: { nullable: "string" }, viewpoint: { isHidden: "boolean" } });
        assert.deepEqual(args, { produces: { field: "id", kind: "teams.chat" }, skipSelect: true, pagingKey: "$skiptoken" });
      } else assert.deepEqual(args, row.authority === "calendar.work.occurrences"
        ? { args: { startDateTime: "dateTime", endDateTime: "dateTime" }, calendarWindowDays: 31 } : {});
      compare(binding.source, { ...proof, target: "me" }, transport);
      return;
    }
    verifyBinding(binding, proof, entry.transport, entry.anchor);
    const { transport } = entry;
    if (proof.kind === "alternate" && driveCalculation(transport)) {
      helpers.set(proof.sourceId, driveWorkbookProof(transport, id => members.get(id), pages, "beta"));
    }
    if ("role" in transport && entry.anchor.source.id === proof.sourceId) {
      const scope = mailbox.get(proof.sourceId)?.[2];
      if (scope === null) {
        assert(proof.preflights?.length === 0 && transport.preflights.length === 0 &&
          transport.method === "POST" && JSON.parse(transport.preconditions).guard === "create",
        "expected explicit direct creation");
        return;
      }
      const checks = actionProof(transport)?.checks;
      if (documentSources.has(proof.sourceId)) {
        const saved = JSON.parse(transport.preconditions).verifySaved;
        for (const read of [saved.metadata, saved.content]) {
          const sourceId = read.version + ":" + read.operationId;
          const stored = members.get(sourceId);
          assert(stored?.group.status === "review" && stored.group.effect === "read" &&
            stored.source.topic === "Files" && stored.source.kind === "operation" &&
            stored.source.method === "GET" && stored.source.path === read.path &&
            stored.source.documentation.includes(read.documentation) && stored.source.scopes.includes(read.scope) &&
            pages.get(read.version + ":api/" + read.documentation + ".md")?.includes(read.scope),
          "unverified saved document check");
        }
      }
      const count = checks?.length ?? 1;
      assert(proof.preflights?.length === count && transport.preflights.length === count, "missing or duplicate preflight");
      for (const [index, read] of transport.preflights.entries()) {
        const review: PreflightProof | undefined = proof.preflights[index];
        const check = checks?.[index];
        const suffix = check?.suffix ?? (index ? ".preflight" + (index + 1) : ".preflight");
        assert(review && read.role === "preflight" && read.id === transport.id + suffix &&
          read.authority === transport.id && review.transportId === read.id && text(review.reason) &&
          review.consumer === transport.operationId && read.consumer === review.consumer &&
          read.effect === "read" && read.method === "GET" && read.paging === (check?.paging ?? "single") &&
          read.scope === (check?.scope ?? scope ?? transport.scope), "incorrect preflight binding");
        if (check) assert(review.sourceId === check.sourceId && read.documentation === check.documentation,
          "unexpected action lookup");
        else assert(read.version === transport.version && read.target === transport.target, "incorrect preflight selector");
        const draft: boolean = draftAction(transport.id) && !!check;
        const identity: boolean = draft && review.sourceId === draftIdentity;
        const locked: boolean = transport.id === "mail.copy" && !!check || draft && !check?.paging;
        const get: Binding | ReturnType<typeof copyLookup> | undefined = identity ? identityLookup(auxiliary) :
          locked ? copyLookup(review.sourceId, auxiliary) : members.get(review.sourceId);
        assert(get && get.group.status === "review" && get.group.effect === "read" &&
          get.source.topic === (identity ? "Sign-in" : binding.source.topic) &&
          read.documentation === review.documentation, "unverified preflight source");
        checkRoute(get.source, read, transport.id === "excel.comments.create" ? workbookTemplate(read, byId) : undefined);
        validateCandidate(get.source, review, pages);
        compare(get.source, review, read);
      }
    } else assert(proof.preflights === undefined, "unexpected preflight proof");
  }

  for (const [topic, resolutions] of byTopic) {
    for (const proof of resolutions) {
      const binding = members.get(proof.sourceId);
      assert(binding && binding.source.topic === topic, "unknown or misplaced resolution");
      assert(!decisions.has(proof.sourceId), "overlapping resolution: " + proof.sourceId);
      assert(text(proof.reason), "missing resolution rationale");
      if (proof.kind === "excluded") {
        assert(text(proof.evidence) && matchesPage(binding.source, proof.evidence) &&
          pages.has(binding.source.version + ":api/" + proof.evidence + ".md"), "unverified exclusion evidence");
        decisions.set(proof.sourceId, proof);
        continue;
      }
      if (proof.sourceId === itemSource) assert(proof.transportId === "sharepoint.items.get", "expected item metadata primary");
      if (proof.sourceId === delegatedMessage) assert(proof.transportId === "mail.shared.message", "expected message detail primary");
      if (proof.sourceId === directory) assert(proof.transportId === "people.directory.lookup", "expected basic directory lookup");
      const notebook = notebooks.get(proof.sourceId);
      if (notebook) assert(proof.transportId === "onenote." + notebook && proof.scope === "Notes.Read",
        "expected primary notebook owner read");
      validateSelection(binding, proof);
      const document = documentSources.has(proof.sourceId);
      if (document) documentSiblings(proof, proof.siblings ?? []);
      if (proof.siblings) {
        assert(proof.siblings.length, "empty sibling list");
        const authorities = new Set([proof.transportId]);
        const formats = new Set<string>();
        if (proof.sourceId === stream) {
          assert(proof.kind === "selected" && JSON.parse(proof.preconditions).binary === "textRange",
            "expected text range primary");
        } else if (proof.sourceId === directory || libraryAnchors.has(proof.sourceId)) {
          assert(proof.siblings.length <= (proof.sourceId === libraryRoot ? 6 : proof.sourceId === "v1.0:drives.GetItems" ? 4 : 3));
        }
        else if (vocabularySources.has(proof.sourceId)) assert.equal(proof.siblings.length, siteBranches.has(proof.sourceId) ? 3 : 2);
        else if (!document) assert(proof.siblings.length === 1, "expected exactly one sibling");
        for (const second of proof.siblings) {
          assert(second.sourceId === proof.sourceId && second.kind === proof.kind && !("siblings" in second) &&
            text(second.reason) && !authorities.has(second.transportId), "invalid sibling authorization");
          authorities.add(second.transportId);
          if (proof.sourceId === stream) {
            const format = JSON.parse(second.preconditions).binary;
            assert(["docx", "pptx", "xlsx"].includes(format) && !formats.has(format), "duplicate or invalid document format");
            assert.equal(second.transportId, "files.document." + format, "unexpected saved file authority");
            assert.deepEqual(JSON.parse(second.preconditions).consumes, JSON.parse(proof.preconditions).consumes,
              "different saved file producers");
            formats.add(format);
          } else if (libraryAnchors.has(proof.sourceId)) {
            libraryPair(proof, second);
          } else if (siteNavigationPairs.has(proof.sourceId)) {
            siteNavigationPair(proof, second, byId.get(second.transportId));
          } else if (vocabularySources.has(proof.sourceId) && vocabularyPair(proof, second, byId.get(second.transportId))) {
            // The exact sibling has independent site and parent checks.
          } else if (siteBranches.has(proof.sourceId)) {
            siteBranchPair(proof, second, byId.get(second.transportId));
          } else if (proof.sourceId === itemSource) {
            titlePair(proof, second);
          } else if (proof.sourceId === delegatedMessage) {
            previewPair(proof, second);
          } else if (proof.sourceId === directory) {
            directoryPair(proof, second);
          } else if (profilePairs.has(proof.sourceId)) {
            profilePair(proof, second, byId);
          } else if (notebooks.has(proof.sourceId)) {
            notebookPair(proof, second);
          } else if (calendarPairs.has(proof.sourceId)) {
            assert.deepEqual([proof.transportId, second.transportId], calendarPairs.get(proof.sourceId), "invalid calendar pair");
          } else if (proof.sourceId === teamRoster) {
            teamRosterPair(proof, second, byId);
          } else if (mentions.has(proof.sourceId)) {
            assert.deepEqual([proof.transportId, second.transportId], mentions.get(proof.sourceId), "invalid mention pair");
          } else if (eventRolePairs.has(proof.sourceId)) {
            assert.deepEqual([proof.transportId, second.transportId], eventRolePairs.get(proof.sourceId), "invalid role pair");
          } else if (filingPair(proof.sourceId)) {
            verifyFilingPair(proof, second);
          } else if (!document) checkSibling(proof, second);
          validateSelection(binding, second);
        }
      }
      decisions.set(proof.sourceId, { sourceId: proof.sourceId, kind: proof.kind, transportId: proof.transportId,
        reason: proof.reason, evidence: proof.documentation,
        ...(helpers.has(proof.sourceId) && { preflights: helpers.get(proof.sourceId) }),
        ...(proof.siblings && { siblings: proof.siblings.map(p => p.transportId) }),
        ...(proof.preflights && { preflights: [...new Set([...(helpers.get(proof.sourceId) ?? []),
          ...proof.preflights.map(p => p.sourceId),
          ...(proof.siblings ?? []).flatMap(s => (s.preflights ?? []).map(p => p.sourceId))])] }) });
    }
  }
  for (const { transport, anchor } of registry.values()) {
    const decision = decisions.get(anchor.source.id);
    for (const id of decision?.preflights ?? []) assert(decisions.get(id)?.kind !== "excluded", "excluded preflight");
    assert(decision && (decision.transportId === transport.id || decision.siblings?.includes(transport.id)) &&
      (decision.kind === "selected" || decision.kind === "omission" || decision.kind === "reuse"), "registered transport lacks primary proof for " + transport.id);
  }
  return Array.from(members.keys(), (sourceId): Decision =>
    decisions.get(sourceId) ?? { sourceId, kind: "pending" });
}

// Apply evidence-based exclusions only to still-unassigned source rows.
export function resolvePending(decisions: readonly Decision[], evidence: Evidence, resources: ReadonlySet<string>) {
  const pending = new Set(decisions.filter(d => d.kind === "pending").map(d => d.sourceId));
  const sources = evidence.sources.filter(s => pending.has(s.id));
  const findings = eligibility({ ...evidence, sources }, evidence.sources);
  assert.equal(findings.length, pending.size, "missing eligibility inputs");
  const reviewed = new Map<string, Decision>();
  for (const row of findings) {
    assert(pending.delete(row.sourceId) && text(row.reason), "unexpected eligibility decision");
    if (row.kind === "excluded") {
      const retirement = evidence.operationEvidence?.get(row.sourceId)?.retirement;
      assert(text(row.evidence) && row.evidence.split(", ").every(key =>
        resources.has(key) || evidence.pageScopes.has(key) ||
        (retirement && key === row.sourceId + "#x-ms-deprecation/" + retirement)), "unknown eligibility reference");
    } else assert.equal(row.kind, "pending");
    reviewed.set(row.sourceId, row);
  }
  for (const d of decisions) {
    for (const id of d.preflights ?? []) assert(reviewed.get(id)?.kind !== "excluded", "ineligible helper");
  }
  return decisions.map(d => reviewed.get(d.sourceId) ?? d);
}

export function verifyCoverage(decisions: readonly Decision[]) {
  const pending = decisions.filter(row => row.kind === "pending");
  assert(decisions.length && !pending.length, "coverage review incomplete: " + pending.length + " pending sources");
}
