// Static inspection only. Project public fields, never serialize a registration or its callbacks.
import { createHash } from "node:crypto";
import { baseScopes } from "@m365mcp/graph/src/catalog.ts";
import { operations as mailReads } from "@m365mcp/graph/src/mail.ts";
import { localizedGroup, workload } from "../src/discovery.ts";
import { programRight } from "../src/program-policy.ts";
import { locales, release } from "../src/release-selection.ts";

const digest = (value, format = "hex") => createHash("sha256").update(JSON.stringify(value)).digest(format);
const compare = (a, b) => a < b ? -1 : a > b ? 1 : 0;
const byId = (a, b) => compare(a.id, b.id);

function describe({ id, revision, effect, scopes, limits, requiresAny, requiresRights, requiresEligible }) {
  // Compiled contracts already carry a SHA-256/base64url digest. The original
  // mail actions carry their JSON schemas. A missing limit is distinct from {}.
  const limitsFingerprint = typeof limits === "string" ? limits :
    limits === undefined ? null : digest(limits, "base64url");
  return {
    id, revision, effect, scopes: scopes.toSorted(), limitsFingerprint,
    ...(requiresEligible && { requiresEligible }),
    ...(requiresRights && { requiresRights: requiresRights.toSorted() }),
    ...(requiresAny && { requiresAny: requiresAny.map(g => g.toSorted())
      .sort((a, b) => compare(JSON.stringify(a), JSON.stringify(b))) }),
  };
}

export function releasePolicy() {
  const identityScopes = ["offline_access", "openid", "profile"];
  const delegatedScopes = release.delegatedScopes.toSorted();
  const scopes = [...identityScopes, ...delegatedScopes].sort();
  const rights = release.rights.map(describe).sort(byId);
  const programs = [programRight, ...release.programRights].map(right => ({
    ...describe(right), mode: right.mode,
    reads: right === programRight ? mailReads.map(action => action.op).sort() :
      release.programReads.filter(c => c.operation.topic + ".programs" === right.id).map(c => c.operation.op).sort(),
  })).sort(byId);
  const policy = {
    version: 1, selection: "release", locales, baseScopes: baseScopes.toSorted(), identityScopes, delegatedScopes,
    scopeUnion: scopes, scopeFingerprint: digest(scopes), rights, programs, permittedSearch: !!release.search,
  };
  return { ...policy, policyFingerprint: digest(policy) };
}

export function markdown(policy) {
  const groups = Map.groupBy(policy.rights, workload);
  const table = Array.from(groups.keys()).sort().map(key => {
    const items = groups.get(key);
    const reads = items.filter(r => r.effect === "read").length;
    const programs = policy.programs.filter(r => workload(r) === key);
    const operations = programs.reduce((total, option) => total + option.reads.length, 0);
    return "| " + [localizedGroup(items[0], "en"), reads, items.length - reads, programs.length, operations].join(" | ") + " |";
  });
  const code = value => "`" + value + "`";
  return [
    "# Productivity Connector release policy", "",
    "This offline inventory describes the expanded Microsoft 365 build. It grants no access. Actual choices depend on deployment, administrator approval, account eligibility and individual consent. Each change needs separate approval.", "",
    "Run `node apps/m365/scripts/release-policy.mjs` for exact rights, prerequisites and limits fingerprints. Add `--markdown` to regenerate this summary.", "",
    "## Choices by workload", "",
    "| Workload | Read choices | Change permissions | Optional JavaScript choices | Supported JavaScript reads |",
    "| --- | ---: | ---: | ---: | ---: |", ...table, "",
    "JavaScript requires a qualified runtime, a separate opt-in and the corresponding read permissions." +
      (policy.permittedSearch ? " Cross-workload search uses only permitted sources and has no independent grant." : ""), "",
    "## Microsoft permissions", "",
    "Every connection uses " + policy.baseScopes.map(code).join(", ") + ". The full delegated Graph union includes that base permission.", "",
    policy.delegatedScopes.map(code).join(", "), "",
    "Identity and renewal also require " + policy.identityScopes.map(code).join(", ") + ".", "",
    "The consent interface supports " + policy.locales.map(code).join(", ") + ".", "",
    "| SHA-256 fingerprint | Value |", "| --- | --- |",
    "| Installer scope union | " + code(policy.scopeFingerprint) + " |",
    "| Release policy | " + code(policy.policyFingerprint) + " |", "",
  ].join("\n");
}

if (import.meta.main) {
  const args = process.argv.slice(2);
  if (args.length > 1 || (args.length && !["--json", "--markdown"].includes(args[0]))) {
    process.stderr.write("Usage: node apps/m365/scripts/release-policy.mjs [--json | --markdown]\n");
    process.exitCode = 2;
  } else {
    const policy = releasePolicy();
    process.stdout.write(args[0] === "--markdown" ? markdown(policy) : JSON.stringify(policy) + "\n");
  }
}
