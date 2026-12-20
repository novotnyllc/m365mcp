import { calculatorEvidence, calculatorReport } from "./catalog/drive-calculator-replay.ts";
import { lookupSample, verifyDriveModel } from "./catalog/provenance-drive-calculators.ts";
import { sdkReadEvidence, sdkReadSamples } from "./catalog/provenance-sdk-reads.ts";
import { enrolledDriveWorkbooks, heldDriveWorkbooks } from "./catalog/resolution-drive-workbook.ts";
import { betaSessionSamples, driveSamples, driveWorkbookEvidence } from "./catalog/provenance-drive-workbook.ts";
import { librarySources } from "./catalog/resolution-libraries.ts";
import { driveFeedConflicts } from "./catalog/eligibility-drive-feeds.ts";
import { assertEligibleCounterparts } from "./catalog/eligibility.ts";
import { calendarDelegation, calendarWindowDelegation, contactDelegation, sharedCalendar, sharedContacts } from "./catalog/provenance-delegated.ts";
import { reviewedVersions } from "./catalog/resolution-versions.ts";
import { assertPeoplePages, oneChildEvidence } from "./catalog/provenance-people.ts";
import { chatSelfEvidence, recentSelfEvidence, selfEvidence } from "./catalog/provenance-self.ts";
import { modelIndex } from "./catalog/provenance-models.ts";
import assert from "node:assert/strict";
import { assertNoteParents, noteParentTasks } from "./catalog/provenance-note-parents.ts";
import { assertNoteUpdate } from "./catalog/eligibility-onenote.ts";
import { assertGrantPages } from "./catalog/eligibility-grants.ts";
import { assertOperationDescriptions } from "./catalog/eligibility-operation.ts";
import { assertManagementPages } from "./catalog/eligibility-management.ts";
import { assertAdministrativeModels } from "./catalog/areas/cross-workload.metadata.ts";
import { callDelegationNotice } from "./catalog/areas/cross-workload.evidence.ts";
import { draftReferences } from "./catalog/resolution-mail-drafts.ts";
import { copyAliases } from "./catalog/resolution-copy.ts";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { projectionIndex, type ProjectionIndex } from "./catalog/provenance-projection.ts";
import { functionSchema, functionEvidence } from "./catalog/provenance-functions.ts";
import { documentationSource, families, type Area, type Evidence, type Source } from "./catalog/families.ts";
import { evidenceChanges, evidenceReads } from "../packages/graph/src/registry.ts";
import { resolvePending, resolveSources, trustedChanges, trustedReads, verifyCoverage, verifyPrerequisites, type Resolution } from "./catalog/resolution.ts";
import { calendarViewEvidence, groupDeltaEvidence, ownerPermissions, reminderOperationEvidence } from "./catalog/provenance-calendar.ts";
import { noteLocationLinks } from "./catalog/provenance-note-location.ts";
import { calendarEvidence, reminderEvidence, ownRootEvidence, placeEvidence, messageAttachmentEvidence, sharedInboxEvidence, noteEvidence, resourceEvidence, siteEvidence } from "./catalog/provenance-resources.ts";
import { comparisons, entryPoints, reviewGroups } from "./catalog/resolution-groups.ts";
import { provenance } from "./catalog/provenance.ts";
import { scope } from "./catalog/scope.ts";
import { reference, reconcile, template, verbs, type Omission } from "./catalog/docs.ts";
import { report, type Row, type Gap } from "./catalog/report.ts";
import { JSON_SCHEMA, load } from "js-yaml";

const versions = ["v1.0", "beta"] as const;
type Selection = {
  purpose: "mail" | "sign-in" | "mail-effect";
  scope?: string;
  version: string;
  method: string;
  path: string;
  operationId: string;
  documentation: string;
  reason: string;
};
type Policy = {
  selected: Selection[];
  omissions?: Omission[];
  excluded: { method: string; suffix: string; reason: string }[];
};
type Pin = { sha256: string; blob?: string };
const lock: Policy & {
  metadata: Record<"v1.0" | "beta", Pin> & { commit: string };
  docs: Pin & { commit: string; permissions: string; permissionsBlob: string };
  inventory: unknown;
} = JSON.parse(readFileSync(join(import.meta.dirname, "../packages/graph/openapi.lock"), "utf8"));

function sha256(input: string | Buffer) {
  return createHash("sha256").update(input).digest("hex");
}

function blob(input: Buffer) {
  return createHash("sha1").update("blob " + input.length + "\0").update(input).digest("hex");
}

export function verify(input: Buffer, pin: Pin) {
  assert.equal(sha256(input), pin.sha256, "source SHA-256 mismatch");
  if (pin.blob) assert.equal(blob(input), pin.blob, "Git blob mismatch");
  return input;
}

function record(input: unknown): input is Record<string, unknown> {
  return typeof input === "object" && input !== null && !Array.isArray(input);
}

function object(input: unknown) {
  assert(record(input), "expected OpenAPI object");
  return input;
}

// Compare the entire contract, including shared schemas, without depending on key order.
function canonical(_key: string, value: unknown) {
  if (!record(value)) return value;
  return Object.fromEntries(Object.keys(value).sort().map(key => [key, value[key]]));
}

const identity = new Map([
  ["/me", "me.user.GetUser"],
  ["/organization", "organization.organization.ListOrganization"],
]);

const mailEffects = new Map([
  ["POST /me/messages/{message-id}/move", "Mail.ReadWrite"],
  ["POST /me/messages", "Mail.ReadWrite"],
  ["POST /me/messages/{message-id}/createReply", "Mail.ReadWrite"],
  ["PATCH /me/messages/{message-id}", "Mail.ReadWrite"],
  ["POST /me/sendMail", "Mail.Send"],
  ["GET /me/mailFolders/{mailFolder-id}", "Mail.ReadWrite"],
]);

export function checkPurpose(selection: Selection) {
  const grant = mailEffects.get(selection.method + " " + selection.path);
  if (grant || selection.purpose === "mail-effect") {
    assert(grant && selection.purpose === "mail-effect" && selection.version === "v1.0" &&
      selection.scope === grant, "invalid mail effect selection");
    return;
  }
  assert.equal(selection.scope, undefined, "unexpected scope");
  const id = identity.get(selection.path);
  if (id) {
    assert(selection.purpose === "sign-in" && selection.method === "GET" &&
      selection.version === "v1.0" && selection.operationId === id, "invalid sign-in selection");
  } else {
    assert.equal(selection.purpose, "mail", "unknown sign-in route");
  }
}

const pathProperties = new Set(["description", "summary", "parameters", "servers"]);

export function inventory(
  version: string, yaml: string, pages: Map<string, string>, policy: Policy,
  emit: (row: object) => void, includes = new Map<string, string>(), rows: Row[] = [], gaps: Gap[] = [],
  pendingSources?: Evidence, projections?: ProjectionIndex, metadataRevision?: string, calculatorModel?: Buffer,
) {
  const document = object(load(yaml, { schema: JSON_SCHEMA }));
  assert.equal(object(document.info).version, version);
  const paths = object(document.paths);
  if (calculatorModel) verifyDriveModel(version, calculatorModel, paths, object(object(document.components).schemas));
  if (metadataRevision !== undefined) {
    assertManagementPages(version, pages);
    assertOperationDescriptions(version, paths, pages);
    assertGrantPages(pages);
    assertNoteUpdate(pages);
    assertNoteParents(version, pages, paths, object(object(document.components).schemas));
    assertAdministrativeModels(version, metadataRevision, yaml, paths, object(object(document.components).schemas));
  }
  const models = modelIndex(paths, document.components);
  const selected = policy.selected.filter(s => s.version === version);
  selected.forEach(checkPurpose);
  const docs = new Map([...pages].map(([slug, page]) => [slug, reference(page, includes, version)]));
  const references = new Map<string, string[]>();
  for (const [slug, page] of docs) {
    pendingSources?.apiRequests?.set(version + ":api/" + slug + ".md", new Set([...page.requests, ...page.examples]));
    for (const key of page.requests) {
      const matches = references.get(key) ?? [];
      matches.push(slug);
      references.set(key, matches);
    }
  }
  const ids = new Set<string>();
  const templates = new Set<string>();
  const counts = { allow: 0, review: 0, excluded: 0 };
  for (const [path, item] of Object.entries(paths)) {
    assert(path.startsWith("/"), "unexpected path key " + path);
    const grouped = object(item)["x-ms-docs-grouped-path"] ?? [];
    assert(Array.isArray(grouped) && grouped.every(p => typeof p === "string"), "invalid grouped navigation");
    for (const [verb, operation] of Object.entries(object(item))) {
      if (pathProperties.has(verb) || verb.startsWith("x-")) continue;
      assert(verbs.has(verb), "unsupported path property " + verb);
      const method = verb.toUpperCase();
      const { operationId } = object(operation);
      assert(typeof operationId === "string" && operationId && !ids.has(operationId), "missing or duplicate operationId");
      ids.add(operationId);
      templates.add(template(method, path));
      const allow = selected.find(s => s.method === method && s.path === path);
      const { topic, subgroup, reason } = allow?.purpose === "sign-in"
        ? { topic: "Sign-in", subgroup: path, reason: undefined }
        : scope(path);
      const deny = policy.excluded.find(s => s.method === method && path.endsWith(s.suffix))?.reason ?? reason;
      if (allow) {
        assert(!deny, "excluded route selected");
        if (allow.purpose === "mail") assert.equal(method, "GET", "unexpected mail write");
        assert.equal(operationId, allow.operationId);
        assert(allow.reason.trim() && allow.documentation.trim(), "missing selection evidence");
      }
      const status = allow ? "allow" : deny ? "excluded" : "review";
      counts[status]++;
      const evidence = references.get(template(method, path)) ?? [];
      const row: Row = {
        version, method, path, operationId, status, topic, subgroup, grouped,
        reason: allow?.reason ?? deny ?? "No reviewed mapping",
        scopes: [...new Set(evidence.flatMap(slug => docs.get(slug)?.scopes ?? []))].sort(),
        selector: path.split("/")[1] ?? "",
        unusual: path.includes("(") || path.includes("$") || path.includes(":") || !["GET","POST","DELETE","PATCH","PUT"].includes(method),
      };
      rows.push(row);
      const parameters = [object(item).parameters, object(operation).parameters].flatMap(value =>
        Array.isArray(value) ? value.map(p => object(p).name ?? object(p).$ref) : []);
      const body = Boolean(object(operation).requestBody);
      emit({ ...row, purpose: allow?.purpose, documentation: evidence, parameters, body });
      const auxiliary = version === "v1.0" && method === "GET" && (
        (allow?.purpose === "sign-in" && operationId === "me.user.GetUser") ||
        (allow?.purpose === "mail-effect" && operationId === "me.GetMailFolders") ||
        (allow?.purpose === "mail" && operationId === "me.GetMessages"));
      const sink = status === "review" ? pendingSources?.sources : auxiliary ? pendingSources?.auxiliary : undefined;
      if (sink) {
        assert(parameters.every(p => typeof p === "string"), "invalid parameter evidence");
        const detail = object(operation);
        if (method === "GET") projections?.capture(version + ":" + operationId, path, detail, document.components);
        if (version === "v1.0" && method === "POST" && pendingSources?.functionNames) {
          const name = functionSchema(operationId, detail);
          if (name) pendingSources.functionNames.add(name);
        }
        pendingSources?.models?.set(version + ":" + operationId, models(path, detail));
        pendingSources?.groupSchemas?.set(version + ":" + operationId,
          sha256(JSON.stringify([detail.requestBody, detail.responses], canonical)));
        const url = object(detail.externalDocs ?? {}).url;
        const { version: retirement, removalDate, description } = object(detail["x-ms-deprecation"] ?? {});
        if (typeof url === "string" || typeof retirement === "string" || typeof removalDate === "string") {
          pendingSources?.operationEvidence?.set(version + ":" + operationId, {
            ...(typeof url === "string" && { url }), ...(typeof retirement === "string" && { retirement }),
            ...(typeof removalDate === "string" && { removalDate }), ...(typeof description === "string" && { description }),
          });
        }
        sink.push({
          id: version + ":" + operationId, kind: "operation", version, method, path, operationId,
          topic, subgroup, grouped, selector: row.selector, unusual: row.unusual, scopes: row.scopes,
          documentation: evidence, parameters, body,
        });
      }
    }
  }
  assert.equal(counts.allow, selected.length, "missing or duplicate selected route");

  // Documentation templates are hints only. A matching path does not establish equivalence.
  let unmatched = 0;
  let unparsed = 0;
  let pagesForReview = 0;
  let advisory = 0;
  let pendingDocs = 0;
  const omissions = policy.omissions ?? [];
  for (const decision of omissions.filter(d => d.version === version)) {
    assert(docs.has(decision.documentation), "missing exception page");
  }
  for (const [slug, { requests, examples, scopes, unsupported }] of docs) {
    const missing = reconcile(version, slug, requests, templates, omissions);
    const pending = missing.filter(m => m.status === "review");
    const hints = [...examples].filter(key => !templates.has(key) && !requests.has(key));
    if (!requests.size) unparsed++;
    if (requests.size) unmatched += missing.length;
    advisory += hints.length;
    pendingDocs += pending.length;
    if (unsupported) pendingSources?.unsupported?.add(version + ":api/" + slug + ".md");
    pendingSources?.pageScopes.set(version + ":api/" + slug + ".md", scopes);
    for (const gap of pending) {
      gaps.push({ topic: gap.topic, subgroup: gap.subgroup, scopes });
      pendingSources?.sources.push(documentationSource(version, slug, scopes, gap));
    }
    for (const s of selected.filter(s => s.documentation === slug)) {
      if (s.scope) assert(scopes.includes(s.scope), "missing delegated scope in " + slug);
      assert(requests.has(template(s.method, s.path)), "missing documented request in " + slug);
    }
    const unresolved = pending.length > 0;
    if (unresolved) pagesForReview++;
    emit({ version, documentation: slug, status: unresolved ? "review" : "accounted",
      missing, advisory: hints, scopes, unparsed: requests.size === 0 });
  }
  for (const s of selected) assert(pages.has(s.documentation), "missing page " + s.documentation);
  return {
    contract: sha256(JSON.stringify(document, canonical)),
    reference: sha256(JSON.stringify([pages, includes].map(files =>
      [...files.keys()].sort().map(name => [name, sha256(files.get(name) ?? "")])))),
    paths: Object.keys(paths).length, operations: ids.size, ...counts,
    pages: pages.size, pagesForReview, unmatched, unparsed, advisory, pendingDocs,
  };
}

export function requireCoverage(summaries: { review: number; pendingDocs: number }[]) {
  assert(summaries.length && summaries.every(s => s.review === 0 && s.pendingDocs === 0), "coverage review incomplete");
}

// Pin the exact review set separately. A broad rule must not silently absorb a new route.
export function sourceDigest(sources: readonly Source[]) {
  return sha256(JSON.stringify(sources.map(source => JSON.stringify(source, canonical)).sort()));
}

async function familyReport(evidence: Evidence, mode: string, resourceDir: (version: string) => string, projections?: ProjectionIndex) {
  const { sources, pageScopes } = evidence;
  assert.equal(sources.length, 27_246, "family source count changed");
  const digest = sourceDigest(sources);
  assert.equal(digest, "901aefaa71ac765b6c8dba8302ccc931ef6ecf46ad7493e7733483db32d3c424",
    "pending sources changed, review family membership");
  const resources = versions.map(version => resourceEvidence(version, readFileSync(join(resourceDir(version), "onedrive.md"), "utf8"), evidence));
  const file = (name: string) => readFileSync(join(resourceDir("v1.0"), name), "utf8");
  const betaFile = (name: string) => readFileSync(join(resourceDir("beta"), name), "utf8");
  const driveWorkbookLinks = [...driveWorkbookEvidence(file, evidence), ...driveWorkbookEvidence(betaFile, evidence, "beta")];
  const calculators = calculatorEvidence(file, betaFile, evidence);
  const driveCalculatorLinks = calculators.links.map(({ source }) => ({ source }));
  const sdkReadLinks = versions.flatMap(v => sdkReadEvidence(v,
    (version, path) => readFileSync(join(resourceDir(version), "..", path), "utf8"), evidence));
  for (const link of [...driveWorkbookLinks, ...sdkReadLinks]) pageScopes.set(link.page, link.scopes);
  const functionLinks = functionEvidence(evidence, file("excel.md"), file("workbook.md"),
    file("../../../concepts/excel-use-functions.md"), file("../../../concepts/workbook-best-practice.md"));
  const driveApi = (slug: string) => readFileSync(join(resourceDir("beta"), "../api/" + slug + ".md"), "utf8");
  librarySources(file("team.md"), driveApi("drive-list"), driveApi("drive-get"));
  copyAliases(file("mailfolder.md"));
  draftReferences(slug => file("../api/" + slug + ".md"), file("mailfolder.md"));
  callDelegationNotice(file("../../includes/call-delegation-deprecation.md"));
  const sharedMailLinks = sharedInboxEvidence(file("../../../concepts/outlook-share-messages-folders.md"));
  const sharedContactLinks = contactDelegation(file("../../../concepts/" + sharedContacts + ".md"));
  for (const { source } of [...functionLinks, ...sharedMailLinks, ...sharedContactLinks]) pageScopes.set(source.id, source.scopes);
  const placeLinks = versions.flatMap(v => placeEvidence(v, readFileSync(join(resourceDir(v), "../api/place-list.md"), "utf8"), evidence));
  const childContactLinks = versions.flatMap(v => {
    const page = (slug: string) => readFileSync(join(resourceDir(v), "../api/" + slug + ".md"), "utf8");
    assertPeoplePages(v, page);
    return oneChildEvidence(v, page, evidence);
  });
  for (const link of childContactLinks) pageScopes.set(link.page, link.scopes);
  const selfLinks = versions.flatMap(v => {
    const page = (slug: string) => readFileSync(join(resourceDir(v), "../api/" + slug + ".md"), "utf8");
    return [...selfEvidence(v, page, evidence), chatSelfEvidence(v, page("chat-list"), evidence),
      recentSelfEvidence(v, page("notebook-getrecentnotebooks"), evidence)];
  });
  for (const link of selfLinks) pageScopes.set(link.key, [link.scope]);
  const rootLinks = [ownRootEvidence(file("../api/driveitem-get.md"), evidence)];
  const reminderLinks = versions.map(v => reminderEvidence(v, readFileSync(join(resourceDir(v), "../api/user-reminderview.md"), "utf8"), evidence));
  const resourceSources = [...resources, ...functionLinks, ...sharedMailLinks, ...sharedContactLinks, ...placeLinks, ...rootLinks, ...reminderLinks].map(row => row.source);
  const siteLinks = versions.map(v => siteEvidence(v, readFileSync(join(resourceDir(v), "site.md"), "utf8"),
    readFileSync(join(resourceDir(v), "../api/site-get.md"), "utf8"), evidence));
  const noteLinks = [...versions.map(v => noteEvidence(v, readFileSync(join(resourceDir(v), "../api/page-get.md"), "utf8"), evidence)),
    ...noteLocationLinks(file, evidence)];
  const attachmentLinks = versions.flatMap(v => {
    const page = readFileSync(join(resourceDir(v), "../api/attachment-get.md"), "utf8");
    return [messageAttachmentEvidence(v, page, evidence), messageAttachmentEvidence(v, page, evidence, true)];
  });
  for (const link of attachmentLinks) pageScopes.set(link.page, link.scopes);
  const calendarLinks: { page: string; scopes: string[]; source: Source }[] = versions.flatMap(v => (["calendar-get", "calendar-list-events"] as const).flatMap(slug =>
    calendarEvidence(v, slug, readFileSync(join(resourceDir(v), "../api/" + slug + ".md"), "utf8"), evidence)));
  assert.equal(calendarLinks.length, 28, "changed calendar evidence set");
  calendarLinks.push(calendarViewEvidence(file("../api/user-list-calendarview.md"), evidence));
  calendarLinks.push(...versions.flatMap(version => ownerPermissions(version,
    readFileSync(join(resourceDir(version), "calendarpermission.md"), "utf8"),
    slug => readFileSync(join(resourceDir(version), "../api/" + slug + ".md"), "utf8"), evidence)));
  calendarLinks.push(...versions.flatMap(version => reminderOperationEvidence(version, evidence)));
  calendarLinks.push(...groupDeltaEvidence(driveApi("event-delta"), evidence));
  for (const link of calendarLinks) pageScopes.set(link.page, link.scopes);
  const matrix = new Map(calendarLinks.map(link => [link.source.id, link.source]));
  const guide = file("../../../concepts/" + sharedCalendar + ".md");
  const owners = { pageScopes, sources: sources.map(s => matrix.get(s.id) ?? s) };
  const sharedCalendarLinks = [...calendarDelegation(guide, owners),
    ...calendarWindowDelegation(guide, slug => file("../api/" + slug + ".md"), owners)];
  for (const link of sharedCalendarLinks) pageScopes.set(link.page, link.scopes);
  const pins = { metadata: lock.metadata.commit, docs: lock.docs.commit, digest, resources, driveCalculatorLinks, driveWorkbookLinks, sdkReadLinks, siteLinks, calendarLinks, noteLinks, functionLinks, attachmentLinks, sharedMailLinks, placeLinks, rootLinks, reminderLinks, selfLinks, sharedContactLinks, sharedCalendarLinks, childContactLinks };
  if (mode === "--provenance") return {
    ...pins, candidates: provenance(evidence),
    locked: lock.selected.map(s => ({
      sourceId: s.version + ":" + s.operationId, purpose: s.purpose, method: s.method, path: s.path,
      use: s.purpose === "sign-in" ? "identity" : s.purpose === "mail-effect" && s.method === "GET" ? "preflight" : "task",
    })),
  };
  const dir = join(import.meta.dirname, "catalog/areas");
  const files = existsSync(dir) ? readdirSync(dir).filter(name => /^[a-z-]+\.ts$/.test(name)) : [];
  const areas: Area[] = [];
  const guards: ((input: Evidence) => void)[] = [];
  const proofs = new Map<string, readonly Resolution[]>();
  for (const file of files.sort()) {
    const { area, resolutions = [], assertEvidence }: {
      area: Area; resolutions?: readonly Resolution[]; assertEvidence?: (input: Evidence) => void;
    } = await import("./catalog/areas/" + file);
    if (assertEvidence) guards.push(assertEvidence);
    assert.equal(file, area.topic.toLowerCase().replaceAll(" ", "-") + ".ts", "area topic mismatch");
    areas.push(area);
    proofs.set(area.topic, resolutions);
  }
  const linked = new Map([...driveCalculatorLinks, ...driveWorkbookLinks, ...sdkReadLinks, ...siteLinks, ...calendarLinks, ...noteLinks, ...attachmentLinks, ...sharedCalendarLinks, ...childContactLinks].map(link => [link.source.id, link.source]));
  const resourcePages = new Map<string, string>();
  for (const version of versions) {
    const folder = resourceDir(version);
    for (const file of readdirSync(folder)) {
      if (file.endsWith(".md")) resourcePages.set(version + ":resources/" + file, readFileSync(join(folder, file), "utf8"));
    }
  }
  const reviewed = { ...evidence, resourcePages, sources: sources.map(s => linked.get(s.id) ?? s) };
  for (const guard of guards) guard(reviewed);
  if (mode === "--families") {
    // Validate every rule, then keep supplemental concept rows outside the original family pin.
    const original = new Set(sources.map(s => s.id));
    const pinned = families(areas, [...sources, ...[...sharedMailLinks, ...sharedContactLinks].map(link => link.source)])
      .map(group => ({ ...group, members: group.members.filter(m => original.has(m.source.id)) }))
      .filter(group => group.members.length);
    return { ...pins, pageScopes: Object.fromEntries(pageScopes), families: pinned };
  }
  const groups = families(areas, [...reviewed.sources, ...resourceSources]);

  proofs.set("Excel", [...(proofs.get("Excel") ?? []), ...calculators.links.map(link => link.proof)]);
  const reads = trustedReads(evidenceReads);
  const registered = [...reads, ...trustedChanges(evidenceChanges, reads)];
  const transports = [...registered, ...calculators.direct];
  verifyPrerequisites(transports);
  const available = new Set(resourcePages.keys());
  const held = heldDriveWorkbooks();
  const workbookTransports = trustedReads(held.reads);
  const enrolled = enrolledDriveWorkbooks(registered, workbookTransports);
  const claims = new Map(proofs);
  claims.set("Excel", [...(claims.get("Excel") ?? []), ...held.resolutions]);
  const all = resolveSources(groups, pageScopes, transports, enrolled ? claims : proofs, evidence.auxiliary);
  if (!enrolled && mode === "--resolutions") {
    // Rehearse detached selections without feeding the results into coverage.
    const shadow = [...transports, ...workbookTransports];
    verifyPrerequisites(shadow);
    const rehearsal = resolveSources(groups, pageScopes, shadow, claims, evidence.auxiliary);
    for (const { sourceId } of held.resolutions) {
      const row = rehearsal.find(r => r.sourceId === sourceId);
      assert(row?.kind === "selected" && row.preflights?.length === 3 &&
        all.find(r => r.sourceId === sourceId)?.kind === "pending", "detached workbook review drift");
    }
  }
  const resourceIds = new Set(resourceSources.map(s => s.id));
  const resourceDecisions = all.filter(d => resourceIds.has(d.sourceId));
  assert.equal(resourceDecisions.length, resourceSources.length, "incomplete resource accounting");
  const eligible = resolvePending(all.filter(d => d.kind !== "reuse" && !resourceIds.has(d.sourceId)), reviewed, available);
  const alternates = reviewedVersions(groups, eligible, reviewed, transports, lock);
  // Preserve exclusion conflicts above. Rebuild comparison hints only among
  // the remaining pending sources so every cited sibling stays unresolved.
  const projected = noteParentTasks(groups, alternates, reviewed, reads);
  const decisions = resolvePending(projected, reviewed, available);
  driveFeedConflicts(reviewed, decisions, (v, slug) => readFileSync(join(resourceDir(v), "../api/" + slug + ".md"), "utf8"));
  assertEligibleCounterparts([...decisions, ...resourceDecisions]);
  const reuses = all.filter(d => d.kind === "reuse");
  assert.equal(decisions.length, sources.length, "incomplete source accounting");
  const calculatorSummary = calculatorReport(calculators, decisions);
  if (mode === "--drive-calculators") return calculatorSummary;
  if (mode === "--groups") return {
    ...pins, groups: reviewGroups(groups, [...decisions, ...resourceDecisions], evidence), reuses,
    entryPoints: entryPoints(groups, [...decisions, ...resourceDecisions], evidence, transports),
    comparisons: comparisons(groups, [...decisions, ...resourceDecisions], evidence, transports, projections),
  };
  if (mode === "--coverage") verifyCoverage([...decisions, ...resourceDecisions]);
  return { ...pins, decisions, resourceDecisions, reuses };
}

async function check(stable: string, beta: string, archive: string, mode?: string) {
  const dir = mkdtempSync(join(tmpdir(), "graph-catalog-"));
  try {
    const root = "microsoft-graph-docs-contrib-" + lock.docs.commit;
    const api = (v: string) => root + "/api-reference/" + v + "/api";
    const tables = (v: string) => root + "/api-reference/" + v + "/includes/permissions";
    const resources = (v: string) => root + "/api-reference/" + v + "/resources";
    const permissions = root + "/" + lock.docs.permissions;
    execFileSync("tar", ["-xzf", "-", "-C", dir, permissions, ...versions.map(api), ...versions.map(tables), ...versions.map(resources),
      root + "/" + lookupSample, ...betaSessionSamples.map(sample => root + "/api-reference/beta/" + sample),
      ...driveSamples.map(sample => root + "/api-reference/v1.0/" + sample),
      ...versions.flatMap(v => sdkReadSamples(v).map(sample => root + "/api-reference/" + v + "/" + sample)),
      root + "/api-reference/includes/call-delegation-deprecation.md",
      root + "/concepts/onenote-get-content.md", root + "/concepts/onenote-input-output-html.md",
      ...[sharedCalendar, sharedContacts].map(slug => root + "/concepts/" + slug + ".md"),
      root + "/concepts/outlook-share-messages-folders.md", root + "/concepts/excel-use-functions.md", root + "/concepts/workbook-best-practice.md"], {
      input: verify(readFileSync(archive), lock.docs),
    });
    assert.equal(blob(readFileSync(join(dir, permissions))), lock.docs.permissionsBlob);
    for (const path of identity.keys()) assert(lock.selected.some(s => s.path === path), "missing sign-in selection");
    assert.equal(lock.selected.filter(s => s.purpose === "mail-effect").length, mailEffects.size, "missing mail effect");
    assert(lock.selected.every(s => versions.some(v => v === s.version)), "unrecognized selection version");
    assert(lock.omissions?.every(s => versions.some(v => v === s.version)), "unrecognized exception version");
    const rows: Row[] = [];
    const listing: object[] = [];
    const evidence: Evidence | undefined = mode && ["--families", "--coverage", "--resolutions", "--groups", "--provenance", "--drive-calculators"].includes(mode)
      ? { sources: [], pageScopes: new Map(), unsupported: new Set(), auxiliary: [], operationEvidence: new Map(), groupSchemas: new Map(), models: new Map(), apiRequests: new Map(), functionNames: new Set() } : undefined;
    const gaps: Gap[] = [];
    const projections = mode === "--groups" ? projectionIndex(trustedReads(evidenceReads)) : undefined;
    const results = versions.map(version => {
      const tableDir = join(dir, tables(version));
      const includes = new Map(readdirSync(tableDir).filter(name => name.endsWith(".md")).map(name =>
        [name, readFileSync(join(tableDir, name), "utf8")]));
      const docs = join(dir, api(version));
      const pages = new Map(readdirSync(docs).filter(name => name.endsWith(".md")).map(name =>
        [name.slice(0, -3), readFileSync(join(docs, name), "utf8")]));
      const pin = lock.metadata[version];
      assert(pin?.blob, "missing metadata pin");
      const bytes = verify(readFileSync(version === "beta" ? beta : stable), pin);
      return [version, inventory(version, bytes.toString(), pages, lock, row => {
        if (mode === "--inventory") listing.push(row);
      }, includes, rows, gaps, evidence, projections, lock.metadata.commit, evidence
        ? readFileSync(join(dirname(version === "beta" ? beta : stable), version + "-Prod.csdl")) : undefined)] as const;
    });
    const summary = Object.fromEntries(results);
    console.error(JSON.stringify(summary, null, 2));
    assert.deepEqual(summary, lock.inventory, "catalog drift requires review");
    for (const row of listing) console.log(JSON.stringify(row));
    if (evidence && mode) {
      const report = await familyReport(evidence, mode, v => join(dir, resources(v)), projections);
      if (mode !== "--coverage") console.log(JSON.stringify(report));
    }
    if (mode === "--summary") console.log(JSON.stringify(report(rows, gaps), null, 2));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

if (import.meta.main) {
  const [stable, beta, archive, mode, ...extra] = process.argv.slice(2);
  assert(stable && beta && archive && !extra.length && (!mode || ["--inventory", "--summary", "--coverage", "--families", "--resolutions", "--groups", "--provenance", "--drive-calculators"].includes(mode)),
    "node scripts/catalog.ts <v1.0.yaml> <beta.yaml> <docs.tar.gz> [--inventory|--summary|--coverage|--families|--resolutions|--groups|--provenance|--drive-calculators]");
  await check(stable, beta, archive, mode);
}
