import { filingAction } from "./approval-mail-filing.ts";
import { Buffer } from "node:buffer";
import { digest, opaque, requireValid } from "@m365mcp/broker/src/clients.ts";
import type { Signals } from "@m365mcp/broker/src/signals.ts";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { subject, type Keyring } from "@m365mcp/broker/src/state.ts";
import { GraphError, rights as mailReads } from "@m365mcp/graph/src/mail.ts";
import { effectRights, removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { referencePattern } from "@m365mcp/graph/src/references.ts";
import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectGuidance, EffectOutcome, EffectPlan, EffectReview } from "@m365mcp/graph/src/effects.ts";
import { effectRegistry } from "@m365mcp/graph/src/effect-registry.ts";
import type { MailReader } from "@m365mcp/graph/src/transport.ts";
import { localeFor } from "@m365mcp/broker/src/screen.ts";
import { accepted, mailApprovals, removalApproval, renderApproval, type ApprovalText } from "./approval.ts";

// Only these authenticated-user collections have no existing item to prove.
// The compiler independently pins each request body, route and permission.
const personalCreates = new Map([
  ["mail.folders.create", "/me/mailFolders"],
  ["mail.categories.create", "/me/outlook/masterCategories"],
  ["meetings.online.create", "/me/onlineMeetings"],
  ["tasks.todo.createList", "/me/todo/lists"],
  ["onenote.createNotebook", "/me/onenote/notebooks"],
  ["people.contacts.createFolder", "/me/contactFolders"],
  ["people.contacts.create", "/me/contacts"],
]);
const lifetime = 600_000;
const retention = 30 * 86_400_000;
export const intentPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-7[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
const unavailable = "Check the destination before taking further action. Never retry an uncertain change.";
const unconfirmed = "No change was made. Request a fresh review if it is still needed.";

// A first-use time bound prevents a replay after the last duplicate guard expires.
export function newIntentId() {
  const time = Date.now().toString(16).padStart(12, "0");
  return time.slice(0, 8) + "-" + time.slice(8) + "-7" + crypto.randomUUID().slice(15);
}

type Input = { intentId: string; op: string; args: unknown; rev: string };
export type ApprovedChange = {
  change: ChangeContract;
  scope: "personal" | "shared";
  submitLabel: Record<"en" | "es" | "ja", string>;
  translations: Record<"es" | "ja", EffectGuidance>;
};
type Proposal = Input & { ref: string; review: EffectReview; contract: string };
type Receipt = {
  hash: string; right: string; removal?: true;
  referenceGrant?: string;
} & (EffectOutcome | { status: "NotSent" } | { status: "Dispatching" });
type Row = {
  id: string; lineage: string; mailbox: string; expires: number; deadline: number | null;
  ref: string | null; proposal: string | null; receipt: string | null;
};
type Result = {
  intentId: string; status: EffectOutcome["status"] | "NotSent" | "Proposed" | "Unavailable";
  approvalUrl?: string; id?: string; guidance?: string;
};

function binding({ id, lineage, mailbox, expires }: Row, grant: Grant) {
  const owner = subject(grant.identity);
  // Preserve existing mailbox receipts. Shared resource locks do not identify the approver.
  return ["m365:receipt:v1", id, lineage, mailbox, expires, grant.clientId, ...(mailbox === owner ? [] : [owner])];
}

// A status can outlive the grant version that issued its reference. Old mailbox
// receipts also used id for raw provider IDs. Neither can supply a current reference.
function mailReferenceGrant(grant: Grant, revision: string, right: string) {
  // Earlier move receipts did not establish continuity across the changed ID.
  const format = right === "mail.move" ? "m365:verified-move:v1" : "m365:mail-reference:v2";
  return digest(JSON.stringify([format, revision,
    grant.generation, grant.revision, grant.rev, grant.policyVersion]));
}

function approvalBinding(row: Row, grant: Grant) {
  return ["m365:approval:v1", ...binding(row, grant), row.ref, row.deadline,
    grant.generation, grant.revision, grant.rev, grant.policyVersion];
}

export function effects(sql: SqlStorage, keys: Keyring, reader: MailReader, selected: readonly ApprovedChange[] = [],
  signals?: Pick<Signals, "count">) {
  const plan = effectRegistry(selected.map(item => item.change));
  const meetingCreate = selected.find(({ change }) => change.operation.op === "meetings.online.create")?.change.right;
  const copyFor = new Map(mailApprovals);
  const dependencies = new Map<string, readonly string[]>();
  const shared = new Set<string>();
  const requiresProof = new Set(["mail.move", "mail.createReply", "mail.editDraft"]);
  const mailRights = new Map<string, Grant["rights"][number]>(
    [...effectRights, ...mailReads, removalRight].map(right => [right.id, right]));
  for (const { change, scope, submitLabel, translations } of selected) {
    const { op, label } = change.operation;
    dependencies.set(op, change.requiresRights);
    if (change.requiresProof !== false) requiresProof.add(op);
    else if (scope !== "personal" || change.transport.method !== "POST" || change.transport.version !== "v1.0" ||
        personalCreates.get(op) !== change.transport.path) throw new Error("Invalid root creation");
    if (scope === "shared" && !op.startsWith("mail.")) shared.add(op);
    else if (scope !== "personal" || change.transport.target !== (op === "mail.unsubscribe" ? "users" : "me")) {
      throw new Error("Invalid change scope");
    }
    const copy: ApprovalText = {
      en: { ...change.guidance, title: label.en, submitLabel: submitLabel.en },
      es: { ...translations.es, title: label.es, submitLabel: submitLabel.es },
      ja: { ...translations.ja, title: label.ja, submitLabel: submitLabel.ja },
    };
    for (const { title, submitLabel, reconcile, changed, consequence } of Object.values(copy)) {
      if (![title, submitLabel, reconcile, changed, consequence].every(value => value?.trim())) {
        throw new Error("Incomplete change instructions");
      }
    }
    copyFor.set(op, copy);
  }

  function authorized(grant: Grant, id: string) {
    const selected = grant.rights.find(right => right.id === id);
    const expected = mailRights.get(id);
    if (expected && (!selected || selected.revision !== expected.revision || selected.effect !== expected.effect ||
        selected.scopes.length !== expected.scopes.length || !expected.scopes.every(scope => selected.scopes.includes(scope)))) return;
    return selected;
  }

  // Additional local choices are conjunctive. Shared provider scopes never stand in for them.
  function authority(grant: Grant, op: string, removal?: true) {
    if (removal && op !== "mail.move") return;
    const copy = removal ? removalApproval : copyFor.get(op);
    const right = authorized(grant, op);
    if (!right || !copy) return;
    const required = (removal ? ["mail.remove"] : dependencies.get(op) ?? []).map(id => authorized(grant, id));
    if (required.includes(undefined)) return;
    return { right, copy, required };
  }

  function referenceGrant(grant: Grant, right: Grant["rights"][number]) {
    if (mailApprovals.has(right.id)) return mailReferenceGrant(grant, right.revision, right.id);
    if (meetingCreate && right.id === meetingCreate.id && right.revision === meetingCreate.revision &&
        right.limits === meetingCreate.limits) return reader.meetingReferenceGrant(grant);
  }

  function contract(grant: Grant, effect: EffectPlan, removal?: true) {
    const current = authority(grant, effect.right, removal);
    if (!current) throw new GraphError("unavailable");
    const { right, copy, required } = current;
    return digest(JSON.stringify([right, effect.transportRevision, effect.lock, copy, shared.has(effect.right), ...required]));
  }

  // Keep the signed-in mailbox fence across connections and independently issued
  // references. Other resources use the resolved target, never the request token.
  function lockKey(grant: Grant, op: string, review: EffectReview) {
    const owner = subject(grant.identity);
    if (mailApprovals.has(op) || filingAction(op) || op === "mail.createReplyAll" || op === "mail.createForward" ||
        op === "mail.copy" || op === "mail.messages.organize" || op === "mail.recall" ||
        op === "mail.unsubscribe" || op === "mail.folders.markRead") return owner;
    if (!review.target || !/^[A-Za-z0-9_-]{43}$/.test(review.target)) throw new GraphError("unavailable");
    return digest(JSON.stringify(["m365:target:v1", shared.has(op) ? null : owner, review.target]));
  }

  sql.exec(`CREATE TABLE IF NOT EXISTS m365_effects(
    id TEXT PRIMARY KEY, lineage TEXT NOT NULL, mailbox TEXT NOT NULL, expires INTEGER NOT NULL,
    deadline INTEGER, ref TEXT UNIQUE, proposal TEXT, receipt TEXT, unresolved INTEGER NOT NULL DEFAULT 0);
    CREATE INDEX IF NOT EXISTS effect_expiry ON m365_effects(expires);
    CREATE INDEX IF NOT EXISTS effect_deadline ON m365_effects(deadline);
    CREATE INDEX IF NOT EXISTS effect_lineage ON m365_effects(lineage);
    CREATE UNIQUE INDEX IF NOT EXISTS effect_fence ON m365_effects(mailbox) WHERE unresolved=1`);
  // Hold through the final read and dispatch across all connections to the resource.
  const active = new Set<string>();

  function expire(now: number) {
    sql.exec("DELETE FROM m365_effects WHERE expires<=?", now);
    sql.exec("UPDATE m365_effects SET deadline=NULL,ref=NULL,proposal=NULL WHERE deadline<=?", now);
  }

  function lookup(grant: Grant, intentId: string, effect?: EffectPlan, hash?: string): Result | undefined {
    grant.recheck();
    if (!intentPattern.test(intentId)) throw new GraphError("invalid_arguments");
    const row = sql.exec<Row>("SELECT * FROM m365_effects WHERE id=? AND expires>?", digest(intentId), Date.now()).toArray()[0];
    if (!row) return;
    const receipt = row.lineage === grant.lineage && row.receipt
      ? keys.open<Receipt>(binding(row, grant), row.receipt) : undefined;
    const current = receipt && authority(grant, receipt.right, receipt.removal);
    if (!receipt || !current) {
      if (effect) throw new GraphError("unavailable");
      return;
    }
    if (effect && hash !== receipt.hash) throw new GraphError("invalid_arguments");
    if (row.proposal && row.deadline && row.deadline > Date.now()) {
      const proposal = keys.open<Proposal>(approvalBinding(row, grant), row.proposal);
      if (effect && contract(grant, effect, receipt.removal) !== proposal.contract) throw new GraphError("unavailable");
      const approvalUrl = effect ? grant.approvalLink(proposal.ref) : undefined;
      return { intentId, status: "Proposed", approvalUrl };
    }
    const copy = current.copy.en;
    if (receipt.status === "Dispatching" || receipt.status === "Unknown") {
      return { intentId, status: "Unknown", guidance: copy.reconcile };
    }
    if (receipt.status === "NotSent") return { intentId, status: "NotSent", guidance: unconfirmed };
    // Earlier copy receipts also checked only metadata. Preserve the sealed record
    // while describing the same limited evidence, without releasing a provider ID.
    if (receipt.right === "mail.copy" && receipt.status === "Completed") {
      return { intentId, status: "Accepted", guidance: accepted(receipt.right, copy.reconcile) };
    }
    const guidance = receipt.status === "Accepted" ? accepted(receipt.right, copy.reconcile)
      : receipt.conflict ? copy.changed : undefined;
    if (receipt.status === "Completed" && receipt.id && referencePattern.test(receipt.id) &&
        receipt.referenceGrant && receipt.referenceGrant === referenceGrant(grant, current.right) &&
        (receipt.referenceExpiresAt ?? 0) > Date.now()) {
      return { intentId, status: receipt.status, id: receipt.id, guidance };
    }
    // Ignore any raw provider ID on receipts sealed by earlier change handlers.
    return { intentId, status: receipt.status, guidance };
  }

  async function propose(grant: Grant, input: Input): Promise<Result> {
    grant.recheck();
    const { intentId, op, rev } = input;
    if (rev !== grant.rev) throw new GraphError("unavailable");
    const effect = plan(grant, op, input.args, reader);
    if (!authority(grant, op)) throw new GraphError("unavailable");
    const hash = digest(JSON.stringify([op, effect.args]));
    const prior = lookup(grant, intentId, effect, hash);
    if (prior) return prior;
    const created = Number.parseInt(intentId.slice(0, 13).replace("-", ""), 16);
    if (created > Date.now() || created + lifetime <= Date.now()) throw new GraphError("unavailable");
    const review = await effect.review();
    const policy = contract(grant, effect, review.removal);
    const raced = lookup(grant, intentId, effect, hash);
    if (raced) return raced;
    const now = Date.now();
    const deadline = Math.min(now + lifetime, review.expiresAt ?? Infinity);
    if (deadline <= now || (requiresProof.has(op) && !Number.isSafeInteger(review.expiresAt))) {
      throw new GraphError("unavailable");
    }
    expire(now);
    const counts = sql.exec<{ pending: number; total: number }>(
      `SELECT (SELECT count(*) FROM m365_effects WHERE deadline IS NOT NULL) AS pending,
        (SELECT count(*) FROM m365_effects) AS total`).one();
    if (counts.pending >= 128 || counts.total >= 100_000) throw new GraphError("throttled");
    const ref = opaque();
    const proposal: Proposal = { intentId, op, rev, args: effect.args, ref, review, contract: policy };
    if (Buffer.byteLength(JSON.stringify(proposal)) > 262144) throw new GraphError("too_large");
    const row: Row = {
      id: digest(intentId), mailbox: lockKey(grant, op, review), lineage: grant.lineage,
      ref: digest(ref), expires: now + retention, deadline, proposal: null, receipt: null,
    };
    const receipt: Receipt = { hash, right: effect.right, removal: review.removal, status: "NotSent" };
    sql.exec(`INSERT INTO m365_effects(id,lineage,mailbox,expires,deadline,ref,proposal,receipt)
      VALUES (?,?,?,?,?,?,?,?)`, row.id, row.lineage, row.mailbox, row.expires, row.deadline, row.ref,
      keys.seal(approvalBinding(row, grant), proposal), keys.seal(binding(row, grant), receipt));
    signals?.count("effect_proposed");
    return { intentId, status: "Proposed", approvalUrl: grant.approvalLink(ref) };
  }

  function pending(ref: string, grant: Grant) {
    grant.recheck();
    const row = sql.exec<Row>(`SELECT * FROM m365_effects WHERE ref=? AND lineage=? AND deadline>?`,
      digest(ref), grant.lineage, Date.now()).toArray()[0];
    requireValid(row?.proposal && row.receipt);
    const proposal = keys.open<Proposal>(approvalBinding(row, grant), row.proposal);
    const effect = plan(grant, proposal.op, proposal.args, reader);
    const receipt = keys.open<Receipt>(binding(row, grant), row.receipt);
    requireValid(proposal.ref === ref && digest(proposal.intentId) === row.id &&
      receipt.removal === proposal.review.removal && proposal.contract === contract(grant, effect, receipt.removal) &&
      proposal.rev === grant.rev &&
      row.mailbox === lockKey(grant, proposal.op, proposal.review) &&
      receipt.status === "NotSent" && receipt.right === effect.right &&
      receipt.hash === digest(JSON.stringify([proposal.op, effect.args])));
    return { row, proposal, effect, hash: receipt.hash, removal: receipt.removal,
      copy: receipt.removal ? removalApproval : copyFor.get(proposal.op) };
  }

  function acknowledgment(mailbox: string, ref: string) {
    const guard = sql.exec<{ id: string }>(
      "SELECT id FROM m365_effects WHERE mailbox=? AND unresolved=1 AND expires>?", mailbox, Date.now()).toArray()[0];
    return guard && digest(JSON.stringify([ref, guard.id]));
  }

  function stop(ref: string) {
    sql.exec("UPDATE m365_effects SET deadline=NULL,ref=NULL,proposal=NULL WHERE ref=?", digest(ref));
  }

  async function confirm(ref: string, grant: Grant, checked?: string, language?: string | null) {
    const { row, proposal, effect, hash, removal, copy } = pending(ref, grant);
    requireValid(copy);
    const { changed, reconcile } = copy[localeFor(language)];
    const { mailbox, id } = row;
    requireValid(!active.has(mailbox) && acknowledgment(mailbox, ref) === checked);
    active.add(mailbox);
    let recorded = false;
    let dispatched = false;
    try {
      const current = await effect.review();
      requireValid(JSON.stringify(current) === JSON.stringify(proposal.review));
      const right = effect.right;
      let expires = 0;
      const outcome = await grant.dispatch(right, bearer => {
        const send = effect.prepare(proposal.review, bearer);
        return () => { dispatched = true; return send(); };
      }, () => {
        // Broker invokes this synchronously in its last authority transaction, before starting fetch.
        requireValid(acknowledgment(mailbox, ref) === checked && contract(grant, effect, removal) === proposal.contract);
        const now = Date.now();
        expires = now + retention;
        const claim: Receipt = { hash, right, removal, status: "Dispatching" };
        sql.exec("UPDATE m365_effects SET unresolved=0 WHERE mailbox=? AND unresolved=1", mailbox);
        sql.exec(`UPDATE m365_effects SET deadline=NULL,ref=NULL,proposal=NULL,receipt=?,expires=?,unresolved=1
          WHERE id=? AND ref=? AND deadline>? AND proposal=? AND receipt=? RETURNING id`,
          keys.seal(binding({ ...row, expires }, grant), claim), expires, id, row.ref, now, row.proposal, row.receipt).one();
      });
      // Only approved, grant-bound references may cross the provider ID boundary.
      const receipt: Receipt = { hash, right, removal, status: outcome.status,
        ...(outcome.status === "Rejected" && outcome.conflict && { conflict: true }) };
      if ((mailApprovals.has(right) || right === meetingCreate?.id) && outcome.id !== undefined) {
        const current = authority(grant, right, removal);
        const stamp = current && referenceGrant(grant, current.right);
        requireValid(stamp && outcome.status === "Completed" && referencePattern.test(outcome.id) &&
          Number.isSafeInteger(outcome.referenceExpiresAt) && (outcome.referenceExpiresAt ?? Infinity) <= Date.now() + lifetime);
        receipt.id = outcome.id;
        receipt.referenceExpiresAt = outcome.referenceExpiresAt;
        receipt.referenceGrant = stamp;
      }
      sql.exec(`UPDATE m365_effects SET receipt=?,unresolved=?
        WHERE id=? AND expires=? AND receipt IS NOT NULL AND unresolved=1 RETURNING id`,
        keys.seal(binding({ ...row, expires }, grant), receipt), outcome.status === "Unknown" ? 1 : 0, id, expires).one();
      recorded = true;
      const counters = {
        Completed: "effect_completed", Accepted: "effect_accepted", Rejected: "effect_rejected", Unknown: "effect_unknown",
      } as const;
      signals?.count(counters[outcome.status]);
      grant.recheck();
      const guidance = outcome.status === "Unknown" ? reconcile : outcome.conflict ? changed :
        outcome.status === "Accepted" && right !== "mail.send" ? accepted(right, reconcile, language) : "";
      return new Response(`${outcome.status}. ${guidance}`);
    } catch {
      if (!recorded) signals?.count(dispatched ? "effect_unknown" : "effect_denied");
      grant.recheck();
      stop(ref);
      const result = lookup(grant, proposal.intentId);
      if (result?.status === "NotSent") return new Response(`Not sent. ${changed}`);
      return new Response(`Unknown. ${reconcile}`);
    } finally {
      active.delete(mailbox);
    }
  }

  return {
    propose,
    async status(grant: Grant, intentId: string): Promise<Result> {
      return lookup(grant, intentId) ?? { intentId, status: "Unavailable", guidance: unavailable };
    },
    approval: {
      async preview(ref: string, grant: Grant, language?: string | null) {
        const { proposal, row, copy } = pending(ref, grant);
        requireValid(!active.has(row.mailbox));
        return renderApproval(grant, proposal, acknowledgment(row.mailbox, ref), language, copy);
      },
      confirm,
      cancel(ref: string, grant: Grant) {
        pending(ref, grant);
        stop(ref);
        signals?.count("effect_denied");
      },
    },
    expire,
    invalidate(lineage: string, retire: boolean) {
      sql.exec(`UPDATE m365_effects SET deadline=NULL,ref=NULL,proposal=NULL,
        receipt=CASE WHEN ? THEN NULL ELSE receipt END WHERE lineage=?`, Number(retire), lineage);
    },
    nextExpiry() {
      const { next } = sql.exec<{ next: number | null }>(
        `SELECT min(due) AS next FROM (SELECT min(deadline) AS due FROM m365_effects
           UNION ALL SELECT min(expires) FROM m365_effects)`).one();
      return next;
    },
  };
}
