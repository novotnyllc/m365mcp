import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { isChangeContract } from "../../packages/graph/src/change.ts";
import { isReadContract } from "../../packages/graph/src/contracts.ts";
import { operations, rights } from "../../packages/graph/src/mail.ts";
import { effectRights } from "../../packages/graph/src/mail-effect-contracts.ts";
import type { families, Source } from "./families.ts";

type Comparison = {
  target: string; effect: string; authority: string; projection: string; paging: string; preconditions: string;
};
export type Candidate = Comparison & {
  version: "v1.0" | "beta"; method: string; path: string; scope: string; documentation: string;
};
export type Transport = Candidate & { id: string; operationId: string };
export type PreflightProof = Candidate & { sourceId: string; transportId: string; consumer: string; reason: string };
export type ChangeTransport = Transport & {
  role: "change"; preflights: readonly (Transport & { role: "preflight"; consumer: string })[];
};
export type Resolution = { sourceId: string; reason: string } & (
  | (Candidate & { kind: "selected" | "alternate" | "alias" | "omission" | "twin" | "reuse"; transportId: string;
      familyEffect?: string; preflights?: readonly PreflightProof[] })
  | { kind: "excluded"; evidence: string }
);
type Groups = ReturnType<typeof families>;
type Group = Groups[number];
type Binding = { group: Group; source: Source };
type Decision = { sourceId: string; kind: Resolution["kind"] | "pending"; transportId?: string; reason?: string; evidence?: string; preflights?: readonly string[] };
function text(value: unknown): value is string {
  return typeof value === "string" && value.length > 0 && value.trim() === value;
}

const fixedNames = [...operations.map(op => op.op), ...rights.map(r => r.id), ...effectRights.map(r => r.id)];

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
    assert(transport.role === "change" && transport.effect === "write" && operation.effect === "write" &&
      right.effect === "write", "expected a registered change");
    assert(transport.id === operation.op && operation.right === right.id && right.id === transport.authority &&
      right.id === transport.id, "mismatched change authority");
    for (const { id } of [transport, ...preflights]) {
      assert(!reserved.has(id), "reserved or duplicate change authority");
      reserved.add(id);
    }
    assert.deepEqual(right.scopes, [transport.scope], "mismatched change scope");
    assert.deepEqual(JSON.parse(transport.preconditions).preflights, preflights, "preflight binding drift");
    const limits = JSON.stringify([1, transport, guidance, operation.label.en]);
    assert.equal(right.limits, createHash("sha256").update(limits).digest("base64url"), "change limits drift");
    return { ...transport, preflights };
  });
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
  assert(text(scope) && source.scopes.includes(scope) &&
    pages.get(version + ":api/" + documentation + ".md")?.includes(scope), "missing delegated scope on cited page");
}

function compare(source: Source, proof: Candidate, transport: Transport) {
  for (const key of ["method", "scope", "target", "effect", "authority", "projection", "paging", "preconditions"] as const) {
    assert(text(proof[key]) && proof[key] === transport[key], "mismatched " + key + " for " + source.id);
  }
}

function checkRoute(source: Source, transport: Transport) {
  // Documentation templates omit placeholder names. Keep every literal and the full selector.
  const path = source.kind === "documentation" ? transport.path.replace(/\{[\w-]+\}/g, "{}") : transport.path;
  assert(transport.operationId === (source.kind === "operation" ? source.operationId : source.id) &&
    transport.version === source.version && path === source.path && transport.method === source.method,
  "transport route mismatch");
}

const routine = new Map([
  ["POST", ["create", "create or assign"]],
  ["PATCH", ["update", "edit or complete", "edit, complete, move or reassign"]],
  ["DELETE", ["delete"]],
]);

function verifyBinding(binding: Binding, proof: Exclude<Resolution, { kind: "excluded" }>,
  transport: Transport, anchor: Binding) {
  const { source, group } = binding;
  compare(source, proof, transport);
  if (transport.effect === "write") {
    assert(proof.familyEffect === group.effect && routine.get(proof.method)?.includes(group.effect),
      "unreviewed change effect");
  } else {
    assert(proof.familyEffect === undefined && group.effect === "read" && transport.effect === "read",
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
      source.path !== original.path && (source.grouped.includes(original.path) || original.grouped.includes(source.path)),
    "invalid navigation alias");
  } else {
    const kind = source.kind === "documentation" ? "omission" : source.id === folderPreflight ? "reuse" : "selected";
    assert(proof.kind === kind &&
      source.id === original.id && transport.documentation === proof.documentation, "invalid primary selection");
  }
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
  const anchors = new Set<string>();
  for (const transport of transports) {
    assert(text(transport.id) && text(transport.operationId) && !registry.has(transport.id), "duplicate or missing transport id");
    const anchor = members.get(transport.version + ":" + transport.operationId) ?? members.get(transport.operationId);
    assert(anchor && anchor.group.status === "review", "untrusted or excluded transport source");
    const { source } = anchor;
    checkRoute(source, transport);
    assert("role" in transport ? transport.role === "change" && transport.effect === "write" :
      transport.effect === "read", "invalid primary role");
    assert(!anchors.has(source.id), "overlapping transport selections");
    anchors.add(source.id);
    registry.set(transport.id, { transport, anchor });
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
      const entry = registry.get(proof.transportId);
      assert(entry, "unregistered transport");
      validateCandidate(binding.source, proof, pages);
      verifyBinding(binding, proof, entry.transport, entry.anchor);
      const { transport } = entry;
      if ("role" in transport && entry.anchor.source.id === proof.sourceId) {
        assert(proof.preflights?.length === 1 && transport.preflights.length === 1, "missing or duplicate preflight");
        const [read] = transport.preflights;
        const [review] = proof.preflights;
        assert(read && review && read.role === "preflight" && read.id === transport.id + ".preflight" &&
          read.authority === transport.id && review.transportId === read.id && text(review.reason) &&
          review.consumer === transport.operationId && read.consumer === review.consumer &&
          read.effect === "read" && read.method === "GET" && read.paging === "single" &&
          read.scope === transport.scope && read.version === transport.version && read.target === transport.target,
        "incorrect preflight binding");
        const get = members.get(review.sourceId);
        assert(get && get.group.status === "review" && get.group.effect === "read" && get.source.topic === topic &&
          read.documentation === review.documentation, "unverified preflight source");
        checkRoute(get.source, read);
        validateCandidate(get.source, review, pages);
        compare(get.source, review, read);
      } else assert(proof.preflights === undefined, "unexpected preflight proof");
      decisions.set(proof.sourceId, { sourceId: proof.sourceId, kind: proof.kind, transportId: proof.transportId,
        reason: proof.reason, evidence: proof.documentation,
        ...(proof.preflights && { preflights: proof.preflights.map(p => p.sourceId) }) });
    }
  }
  for (const { transport, anchor } of registry.values()) {
    const decision = decisions.get(anchor.source.id);
    for (const id of decision?.preflights ?? []) assert(decisions.get(id)?.kind !== "excluded", "excluded preflight");
    assert(decision && decision.transportId === transport.id &&
      (decision.kind === "selected" || decision.kind === "omission" || decision.kind === "reuse"), "registered transport lacks primary proof");
  }
  return Array.from(members.keys(), (sourceId): Decision =>
    decisions.get(sourceId) ?? { sourceId, kind: "pending" });
}

export function verifyCoverage(decisions: readonly Decision[]) {
  const pending = decisions.filter(row => row.kind === "pending");
  assert(decisions.length && !pending.length, "coverage review incomplete: " + pending.length + " pending sources");
}
