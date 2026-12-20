import { createHash } from "node:crypto";
import type { Right } from "@m365mcp/broker/src/grants.ts";
import { baseScopes, rights as mailRights } from "@m365mcp/graph/src/catalog.ts";
import { mailTransportRevision } from "@m365mcp/graph/src/mail-effects.ts";
import { removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import { transportRevision } from "@m365mcp/graph/src/transport.ts";
import { programRight } from "./program-policy.ts";
import { compileSelection, type Registration } from "./registration.ts";

type Pin = readonly [id: string, revision: string, limits: string | null, scopes: readonly string[]];
type MailPin = readonly [...Pin, transport: string];
export type Candidate = {
  reads: readonly string[];
  changes: readonly string[];
  programReads: readonly string[];
  removal: boolean;
  search: boolean;
};

export type ReleasePins = {
  version: 2;
  baseScopes: readonly string[];
  mail: readonly MailPin[];
  removal: Pin | null;
  readTransport: string;
  reads: readonly Pin[];
  changes: readonly Pin[];
  programReads: readonly string[];
  programs: readonly Pin[];
  search: string | null;
  authority: string;
};

export const fingerprint = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("base64url");

export function limitsFingerprint({ limits }: Right) {
  return typeof limits === "string" ? limits : limits === undefined ? null : fingerprint(limits);
}

function pin(right: Right): Pin {
  return [right.id, right.revision, limitsFingerprint(right), right.scopes];
}

function select<T extends { right: Right }>(ids: readonly string[], catalog: readonly T[]) {
  const choices = new Map(catalog.map(c => [c.right.id, c]));
  if (choices.size !== catalog.length || ids.length !== new Set(ids).size) throw new Error("Ambiguous release selection");
  return ids.map(id => {
    const entry = choices.get(id);
    if (!entry) throw new Error("Unavailable release selection");
    return entry;
  });
}

// A candidate can name only registered instances. No aliases, scope overrides,
// synthetic contracts or implicit producer grants enter the release.
export function snapshot(candidate: Candidate): { pins: ReleasePins; registration: Registration } {
  const reads = select(candidate.reads, extraReads);
  const changes = select(candidate.changes, extraChanges);
  const programReads = select(candidate.programReads, reads);
  const registration = compileSelection({ reads, changes, programReads, removal: candidate.removal, search: candidate.search });
  const { rights, programRights, delegatedScopes } = registration;
  const programs = [programRight, ...programRights];
  const search = candidate.search ? searchOperation({ rights, recheck() {} }, reads) : undefined;
  if (candidate.search && !search) throw new Error("Missing search sources");
  const pins: ReleasePins = {
    version: 2,
    baseScopes,
    mail: mailRights.map(right => [...pin(right), right.effect === "read" ? right.revision :
      fingerprint(mailTransportRevision(right.id))]),
    removal: candidate.removal ? pin(removalRight) : null,
    readTransport: transportRevision,
    reads: reads.map(c => pin(c.right)),
    // Typed changes use right.limits verbatim as their transport revision.
    changes: changes.map(c => pin(c.right)),
    programReads: programReads.map(c => c.right.id),
    programs: programs.map(pin),
    search: search ? fingerprint([search.revision, search.args, search.sources]) : null,
    authority: fingerprint([delegatedScopes, [...rights, ...programs].map((r: Right) => [
      r.id, r.revision, limitsFingerprint(r), r.effect, r.mode, r.scopes, r.requiresAny, r.requiresRights, r.requiresEligible,
    ])]),
  };
  return { pins, registration };
}

export function candidateFor(pins: ReleasePins): Candidate {
  return {
    reads: pins.reads.map(([id]) => id), changes: pins.changes.map(([id]) => id),
    programReads: pins.programReads, removal: pins.removal !== null, search: pins.search !== null,
  };
}

export function pinnedRelease(approved: ReleasePins): Registration {
  const { pins, registration } = snapshot(candidateFor(approved));
  if (JSON.stringify(pins) !== JSON.stringify(approved)) throw new Error("Release contract drift");
  return registration;
}
