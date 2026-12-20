import { checkPath, client, Denied, digest, opaque, pinnedName, requireValid, type Authorization, type ClientName } from './clients.ts';
import { hasWorkerPins, InteractionRequired, renew, type Credential, type EntraConfig, type Identity } from './entra.ts';
import { Signals } from './signals.ts';
import { prerequisite, producer, reachable } from './reachability.ts';
export { reachable } from './reachability.ts';
import { policy, subject, Vault, type BrokerEnv, type Policy, type RecordBinding } from './state.ts';

export type Right = {
  id: string;
  revision: string;
  effect: string;
  label: string;
  description: string;
  scopes: readonly string[];
  limits?: unknown;
  mode?: string;
  // Gate eligibility, never select or grant the prerequisite implicitly.
  requiresEligible?: string;
  // Protected references need one selected read producer per group.
  requiresAny?: readonly (readonly string[])[];
  // Additional actions or permissions must each be explicitly selected.
  requiresRights?: readonly string[];
};

// Group order and alternative order carry no authority. Missing rights in a
// staged catalog are unavailable, never permission to bypass the requirement.
function canonicalIds(ids: readonly string[], catalog: Map<string, Right>, accept: (right: Right) => boolean) {
  requireValid(Array.isArray(ids) && ids.length && new Set(ids).size === ids.length);
  for (const id of ids) {
    requireValid(typeof id === 'string' && id.length && !/[\s\p{Cc}\p{Cf}]/u.test(id));
    const right = catalog.get(id);
    requireValid(!right || accept(right));
  }
  return Object.freeze([...ids].sort());
}

function dependencies(groups: NonNullable<Right['requiresAny']>, catalog: Map<string, Right>) {
  requireValid(Array.isArray(groups) && groups.length);
  const sorted = Array.from(groups, group => canonicalIds(group, catalog, producer));
  return Object.freeze(sorted.sort((a, b) => {
    const left = JSON.stringify(a);
    const right = JSON.stringify(b);
    return left < right ? -1 : left > right ? 1 : 0;
  }));
}

export type Eligible = Right & { status: 'on' | 'off' | 'admin-pending' };
export type Grant = {
  identity: Identity;
  clientId: string;
  lineage: string;
  generation: number;
  revision: number;
  rev: string;
  policyVersion: string;
  profileId: string;
  rights: readonly Right[];
  eligible: readonly Eligible[];
  recheck(): void;
  approvalLink(ref: string): string;
  dispatch<T>(id: string, prepare: (bearer: string) => () => Promise<T>, claim?: () => void): Promise<T>;
};
type Summary = string | ((language: string | null) => string);
export type BrokerOptions = {
  signals?: Signals;
  name: string;
  audience: string;
  rights: readonly Right[];
  baseScopes?: readonly string[];
  handle(request: Request, grant: Grant): Promise<Response>;
  subtitle?: Summary;
  startSummary?: Summary;
  describeChoice?(right: Right, language: string | null): Pick<Right, 'label' | 'description'>;
  // Presentation only. The app supplies a localized service and optional static decorative SVG.
  groupChoice?(right: Right, language: string | null): { service: string; separate?: boolean; icon?: string };
  review?(selected: readonly Right[], prior: readonly Right[], language: string | null, clientName?: ClientName):
    { disclosure: string; changes?: readonly string[] };
  choiceAssets?: { css: string; js: string };
  renderChoices?(identity: Identity, rights: readonly Right[], context: {
    clientName?: ClientName; selected: readonly string[]; prior?: readonly string[]; pending: readonly Right[]; language: string | null;
  }): string;
  expire?(now: number): void;
  nextExpiry?(): number | null;
  profile?(identity: Identity, dispatch: <T>(prepare: (bearer: string) => () => Promise<T>) => Promise<T>):
    Promise<Pick<Identity, 'name' | 'email' | 'nickname'>>;
  invalidate?(lineage: string, retire: boolean): void;
  approval?: {
    acceptedSummary?: Summary;
    preview(ref: string, grant: Grant, language: string | null):
      Promise<string | { html: string; submitLabel: string; consequence: string }>;
    confirm(ref: string, grant: Grant, acknowledgment?: string, language?: string | null): Promise<Response>;
    cancel?(ref: string, grant: Grant): void;
  };
};

export type Stamp = Pick<Grant, 'clientId' | 'lineage' | 'generation' | 'revision' | 'rev'>;
export type Ticket = { stamp: Stamp; ref: string; expires: number };
type Family = RecordBinding & Stamp & {
  identity: Identity;
  credential: Credential;
  absolute: number;
  frozen: [string, string][];
  policy: string;
};
export type Offer = {
  auth: Authorization;
  prior?: Stamp;
  retired?: Stamp;
  identity: Identity;
  selected: string[];
  policy: string;
  expires: number;
};
type Replacement = { prior: Stamp; subject: string };
type Code = Offer & { credential: Credential; lineage: string };

const day = 86_400_000;
const checkLifetime = 2 * 60 * 60_000;
export const browserLifetime = 600_000;

// Preserve existing Codex digests, including spent-token and code replay evidence.
// Other pins have a separate namespace even if an older worker is restored.
function boundDigest(clientId: string, value: string) {
  return clientId === client ? digest(value) : 'v2:' + digest(JSON.stringify([clientId, value]));
}

export function stamp({ clientId, lineage, generation, revision, rev }: Stamp): Stamp {
  return { clientId, lineage, generation, revision, rev };
}

export class Authority {
  readonly options: BrokerOptions;
  readonly vault: Vault;
  readonly signals: Signals;
  readonly entra: EntraConfig;
  readonly policy: Policy;
  readonly version: string;
  readonly issuer: string;
  readonly #catalog: readonly Right[];
  readonly #contracts = new Map<string, string>();
  readonly #renewals = new Map<string, Promise<void>>();

  constructor(storage: DurableObjectStorage, env: BrokerEnv, options: BrokerOptions) {
    this.issuer = env.ISSUER;
    this.options = options;
    this.policy = policy(env);
    this.signals = options.signals ?? new Signals(storage);
    this.entra = {
      signals: this.signals,
      clientId: env.ENTRA_CLIENT_ID,
      redirectUri: this.issuer + '/oauth/callback',
      assertion: env.ENTRA_OIDC,
      assertionIssuer: env.ENTRA_OIDC_ISSUER,
      assertionSubject: env.ENTRA_OIDC_SUBJECT,
      tenants: Object.fromEntries(Object.entries(this.policy.tenants).map(([tid, tenant]) => [tid, tenant.reviewed])),
      audience: options.audience,
    };
    // A first deployment can learn its Worker identity while invitations are closed.
    requireValid(typeof env.ENTRA_OIDC?.getToken === 'function');
    requireValid(hasWorkerPins(this.entra) || (env.ENTRA_OIDC_ISSUER === undefined &&
      env.ENTRA_OIDC_SUBJECT === undefined && Object.values(this.policy.tenants).every(t => !t.invited.length)));
    const catalog = new Map(options.rights.map(right => [right.id, right]));
    this.#catalog = options.rights.map(right => {
      const { id, revision, effect, limits, mode, scopes, requiresEligible, requiresAny, requiresRights } = right;
      requireValid(id && revision && effect && !this.#contracts.has(id));
      const contract = [revision, effect, limits, mode, scopes, options.baseScopes];
      const snapshot = { ...right, scopes: Object.freeze([...scopes]) };
      if (requiresEligible !== undefined) {
        const gate = catalog.get(requiresEligible);
        requireValid(requiresEligible && gate && producer(gate) && requiresAny === undefined && requiresRights === undefined);
        contract.push(requiresEligible);
      }
      if (requiresAny !== undefined) {
        snapshot.requiresAny = dependencies(requiresAny, catalog);
        contract.push(snapshot.requiresAny);
      }
      if (requiresRights !== undefined) {
        snapshot.requiresRights = canonicalIds(requiresRights, catalog, item => item.id !== id && prerequisite(item));
        contract.push({ requiresRights: snapshot.requiresRights });
      }
      this.#contracts.set(id, digest(JSON.stringify(contract)));
      return Object.freeze(snapshot);
    });
    // Clear pending authorizations on upgrade and rollback. A single-client
    // worker must never finish a second client's pending flow.
    this.version = digest(JSON.stringify([this.policy, Array.from(this.#contracts), env.ISSUER + checkPath]));
    this.vault = new Vault(storage, env, options.audience, this.signals, options.invalidate);
    this.vault.reconcile(this.policy, this.version, id => this.#reconcile(id));
  }

  invited(identity: Identity) {
    const tenant = this.policy.tenants[identity.tid];
    this.signals.check(tenant && tenant.invited.includes(identity.oid), 'identity');
    return tenant;
  }

  eligible(identity: Identity, active: readonly string[] = []): Eligible[] {
    const tenant = this.invited(identity);
    const permitted = new Set(tenant.rights);
    const enabled = new Set(active);
    const visible = reachable(this.#catalog.filter(right => permitted.has(right.id)), 'eligible');
    const approved = reachable(visible.filter(right =>
      this.scopes([right]).every(scope => tenant.approved.includes(scope))), 'eligible');
    const available = new Set(approved.map(right => right.id));
    const visibleIds = new Set(visible.map(right => right.id));
    return visible.filter(right => !right.requiresEligible || available.has(right.requiresEligible)).map(right => {
      const pending = !available.has(right.id);
      const exposed = pending ? visibleIds : available;
      const choice: Eligible = { ...right, status: pending ? 'admin-pending' : enabled.has(right.id) ? 'on' : 'off' };
      if (right.requiresAny) {
        choice.requiresAny = right.requiresAny.map(group => group.filter(id => exposed.has(id)));
      }
      return choice;
    });
  }

  scopes(rights: readonly Right[]) {
    return [...new Set([...(this.options.baseScopes ?? []), ...rights.flatMap(right => right.scopes)])];
  }

  draft(identity: Identity, selected: readonly string[]) {
    const ids = new Set(selected);
    const rights = this.eligible(identity).filter(right => ids.has(right.id) && right.status !== 'admin-pending');
    requireValid(rights.length === selected.length);
    return reachable(rights, 'selected').length === rights.length ? rights : undefined;
  }

  selection(identity: Identity, selected: readonly string[]) {
    const rights = this.draft(identity, selected);
    requireValid(rights);
    return rights;
  }

  // A single-client rollback will find no matching rights on these families
  // and retire them during reconciliation, before any token can be used.
  #contract(clientId: string, id: string) {
    const contract = this.#contracts.get(id);
    requireValid(contract);
    return clientId === client ? contract : boundDigest(clientId, contract);
  }

  #freeze(clientId: string, selected: string[]): [string, string][] {
    return selected.map(id => [id, this.#contract(clientId, id)]);
  }

  #effective(family: Family) {
    const frozen = new Map(family.frozen);
    const current = this.eligible(family.identity).filter(right =>
      right.status !== 'admin-pending' && frozen.has(right.id) &&
      frozen.get(right.id) === this.#contract(family.clientId, right.id) &&
      this.scopes([right]).every(scope => family.credential.scopes.includes(scope)));
    return reachable(current, 'selected').map(({ status: _status, ...right }) => right);
  }

  #save(family: Family) {
    this.vault.put('family', family.lineage, family, family);
  }

  #restrict(family: Family, selected: string[]) {
    this.vault.invalidate(family.lineage, selected.length ? 'reduce' : 'retire');
    if (!selected.length) return;
    family.frozen = this.#freeze(family.clientId, selected);
    family.policy = this.version;
    family.revision++;
    family.rev = opaque();
    this.#save(family);
    return stamp(family);
  }

  #reconcile(lineage: string) {
    const family = this.vault.read<Family>('family', lineage);
    if (!family) return;
    // A missing pin is valid only for the exact authenticated single-client
    // policy and catalog. Never infer the client from a stale version alone.
    if (!Object.hasOwn(family, 'clientId') &&
      family.policy === digest(JSON.stringify([this.policy, Array.from(this.#contracts)]))) family.clientId = client;
    if (!pinnedName(family.clientId, this.issuer)) return this.vault.invalidate(lineage, 'retire');
    const { tid, oid } = family.identity;
    if (!this.policy.tenants[tid]?.invited.includes(oid)) return this.vault.invalidate(lineage, 'retire');
    const active = this.#effective(family);
    if (family.policy !== this.version || active.length !== family.frozen.length) {
      this.#restrict(family, active.map(right => right.id));
    }
  }

  current(expected: Stamp, reason: 'stale' | 'replacement' = 'stale') {
    this.vault.checkPolicy(this.version);
    const family = this.vault.read<Family>('family', expected.lineage);
    this.signals.check(family && pinnedName(family.clientId, this.issuer) &&
      family.clientId === expected.clientId && family.generation === expected.generation &&
      family.revision === expected.revision && family.rev === expected.rev && family.policy === this.version && family.absolute > Date.now() &&
      family.frozen.length && this.#effective(family).length === family.frozen.length, reason);
    return family;
  }

  #fromToken(id: string, kind: 'access' | 'refresh') {
    const token = this.vault.token(id);
    this.signals.check(token?.kind === kind, 'stale');
    const family = this.vault.read<Family>('family', token.lineage);
    this.signals.check(family && family.generation === token.generation, 'stale');
    return this.current(family);
  }

  predecessor(clientId: string, access: string): Stamp {
    const family = this.#fromToken(boundDigest(clientId, access), 'access');
    this.signals.check(family.clientId === clientId, 'replacement');
    return stamp(family);
  }

  review(offer: Offer) {
    this.vault.checkPolicy(this.version);
    this.signals.check(offer.expires > Date.now() && offer.policy === this.version, 'stale');
    requireValid(pinnedName(offer.auth.clientId, this.issuer) &&
      (!offer.prior || offer.prior.clientId === offer.auth.clientId) &&
      (!offer.retired || offer.retired.clientId === offer.auth.clientId));
    if (offer.prior) this.signals.check(this.current(offer.prior, 'replacement').subject === subject(offer.identity), 'identity');
    if (offer.retired) {
      const pending = this.vault.read<Replacement>('replacement', offer.retired.lineage);
      this.signals.check(pending && pending.prior.clientId === offer.auth.clientId && pending.prior.rev === offer.retired.rev &&
        pending.subject === subject(offer.identity), 'replacement');
    }
    return this.selection(offer.identity, offer.selected);
  }

  // Confirmed reductions survive cancellation, failed consent and failed code redemption.
  save(offer: Offer): Offer | undefined {
    return this.vault.storage.transactionSync(() => {
      this.review(offer);
      if (!offer.prior) return offer.selected.length ? offer : undefined;
      const family = this.current(offer.prior);
      const retained = reachable(this.#effective(family).filter(right => offer.selected.includes(right.id)),
        'selected').map(right => right.id);
      if (retained.length === family.frozen.length) return offer;
      if (offer.selected.length && !retained.length) {
        // broker_records.id alone is the primary key. In this transaction put()
        // replaces the family at the same lineage ID with a non-authorizing
        // replacement record. The predecessor digests can still revoke it, but
        // access and refresh both require a live record of kind family.
        this.vault.invalidate(family.lineage, 'reduce');
        const expires = Math.min(family.expires, offer.expires);
        this.vault.put('replacement', family.lineage, { ...family, expires }, {
          prior: offer.prior, subject: family.subject,
        });
        return { ...offer, expires, prior: undefined, retired: offer.prior };
      }
      const prior = this.#restrict(family, retained);
      return prior && { ...offer, prior };
    });
  }

  cancelReplacement(stamp: Stamp) {
    this.vault.storage.transactionSync(() => {
      const pending = this.vault.read<Replacement>('replacement', stamp.lineage);
      if (pending?.prior.rev === stamp.rev && pending.prior.clientId === stamp.clientId) {
        this.vault.invalidate(stamp.lineage, 'retire');
      }
    });
  }

  #checkConsent(offer: Offer, credential: Credential) {
    const rights = this.review(offer);
    requireValid(credential.expiresAt > Date.now() && rights.length &&
      this.scopes(rights).every(scope => credential.scopes.includes(scope)));
  }

  async complete(offer: Offer, credential: Credential) {
    const { profile } = this.options;
    if (!profile) return this.issue(offer, credential);
    this.#checkConsent(offer, credential);
    const { tid, oid } = offer.identity;
    const nickname = this.invited(offer.identity).label?.trim();
    let active = true;
    const check = () => {
      requireValid(active);
      this.#checkConsent(offer, credential);
    };
    try {
      const labels = await profile({ ...offer.identity, nickname }, async prepare => {
        check();
        const start = prepare(credential.accessToken);
        check();
        const result = await start();
        check();
        return result;
      });
      check();
      const clean = (value?: string) => typeof value === 'string' && value.length <= 254 &&
        !/[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u.test(value) ? value.trim() : '';
      const identity: Identity = { tid, oid, name: clean(labels.name) };
      const email = clean(labels.email);
      if (/^[^@\s]+@[^@\s]+$/.test(email)) identity.email = email;
      const display = clean(labels.nickname);
      if (display) identity.nickname = display;
      return this.issue({ ...offer, identity }, credential);
    } finally {
      active = false;
    }
  }

  issue(offer: Offer, credential: Credential) {
    this.#checkConsent(offer, credential);
    const code = opaque();
    const lineage = offer.prior?.lineage ?? offer.retired?.lineage ?? opaque();
    const expires = Math.min(Date.now() + 60_000, credential.expiresAt, offer.expires);
    requireValid(expires > Date.now());
    this.vault.admit();
    this.vault.storage.transactionSync(() => {
      const binding = { lineage, generation: offer.prior?.generation ?? offer.retired?.generation ?? 0,
        subject: subject(offer.identity), expires };
      if (offer.retired) {
        this.vault.put('replacement', lineage, binding, { prior: offer.retired, subject: binding.subject });
      }
      this.vault.put('code', boundDigest(offer.auth.clientId, code), { ...binding, generation: binding.generation + 1 },
        { ...offer, expires, credential, lineage });
    });
    return code;
  }

  #tokens(family: Family) {
    const now = Date.now();
    family.expires = Math.min(now + 30 * day, family.absolute);
    const accessExpiry = Math.min(now + 900_000, family.expires, family.credential.expiresAt);
    const expires_in = Math.floor((accessExpiry - now) / 1000);
    requireValid(expires_in > 0);
    const access_token = opaque();
    const refresh_token = opaque();
    this.#save(family);
    const accessId = boundDigest(family.clientId, access_token);
    const refreshId = boundDigest(family.clientId, refresh_token);
    this.vault.recordToken('access', accessId, family, accessExpiry);
    this.vault.recordToken('refresh', refreshId, family, family.expires);
    const recheck = () => {
      // Unlike workload results, opaque credentials inherit reductions within a generation.
      const current = this.#fromToken(accessId, 'access');
      const refresh = this.vault.token(refreshId);
      requireValid(current.clientId === family.clientId && current.lineage === family.lineage && current.generation === family.generation &&
        current.credential.expiresAt > Date.now() && refresh?.kind === 'refresh' &&
        refresh.lineage === family.lineage && refresh.generation === family.generation);
    };
    return { token_type: 'Bearer', access_token, refresh_token, expires_in, scope: 'mcp', recheck };
  }

  exchange(clientId: string, code: string, redirect: string, verifier: string) {
    this.signals.check(/^[\w.~-]{43,128}$/.test(verifier), 'callback_binding');
    const challenge = digest(verifier);
    const proof = boundDigest(clientId, JSON.stringify([code, redirect, challenge]));
    const result = this.vault.storage.transactionSync(() => {
      const used = this.vault.token(proof);
      if (used?.kind === 'redeemed') {
        this.vault.retireGeneration(used);
        return;
      }
      const id = boundDigest(clientId, code);
      const offer = this.vault.read<Code>('code', id);
      this.signals.check(offer && offer.auth.clientId === clientId && offer.auth.redirect === redirect && offer.auth.challenge === challenge, 'callback_binding');
      this.review(offer);
      const conflict = (offer.prior || offer.retired) && this.vault.competingCode(offer.lineage, id);
      if (offer.prior || offer.retired) this.vault.invalidate(offer.lineage, 'replace');
      this.vault.sql.exec('DELETE FROM broker_records WHERE id=?', id);
      const family: Family = {
        clientId, lineage: offer.lineage, generation: (offer.prior?.generation ?? offer.retired?.generation ?? 0) + 1,
        revision: (offer.prior?.revision ?? offer.retired?.revision ?? 0) + 1, rev: opaque(), policy: this.version,
        subject: subject(offer.identity), identity: offer.identity, credential: offer.credential,
        frozen: this.#freeze(clientId, offer.selected), absolute: Date.now() + (clientId === client ? 90 * day : checkLifetime), expires: 0,
      };
      this.vault.recordToken('redeemed', proof, family, family.absolute);
      return { tokens: this.#tokens(family), conflict };
    });
    this.signals.check(result, 'code_reuse');
    if (result.conflict) this.signals.count('replacement');
    return result.tokens;
  }

  #renewing(family: Family) {
    const current = this.vault.read<Family>('family', family.lineage);
    this.signals.check(current && current.generation === family.generation &&
      current.credential.refreshToken === family.credential.refreshToken, 'stale');
    return this.current(current);
  }

  async #renew(family: Family) {
    const { identity, credential } = family;
    const scopes = this.scopes(this.#effective(family));
    try {
      const renewed = await renew(this.entra, identity, credential, scopes, () => {
        this.signals.check(this.#renewing(family).rev === family.rev, 'stale');
      });
      this.vault.storage.transactionSync(() => {
        const live = this.#renewing(family);
        // A reduction may have landed during exchange. Keep its ceiling and only rotate the credential.
        const retained = this.scopes(this.#effective(live));
        requireValid(renewed.expiresAt > Date.now() && retained.every(scope => renewed.scopes.includes(scope)));
        this.#save({ ...live, credential: { ...renewed, scopes: retained } });
      });
      this.signals.count('renewed');
    } catch (error) {
      if (error instanceof InteractionRequired) {
        this.vault.storage.transactionSync(() => this.vault.invalidate(this.#renewing(family).lineage, 'retire'));
        throw new Denied();
      }
      throw error;
    }
  }

  async #ready(family: Family, minLife: number) {
    if (family.credential.expiresAt > Date.now() + minLife) return;
    const key = family.lineage + ':' + family.generation;
    let pending = this.#renewals.get(key);
    if (!pending) {
      pending = this.#renew(family).finally(() => this.#renewals.delete(key));
      this.#renewals.set(key, pending);
    }
    await pending;
  }

  #replay(id: string) {
    const token = this.vault.token(id);
    if (token?.kind !== 'spent') return false;
    this.vault.retireGeneration(token);
    return true;
  }

  async refresh(clientId: string, raw: string) {
    const id = boundDigest(clientId, raw);
    this.signals.check(!this.vault.storage.transactionSync(() => this.#replay(id)), 'refresh_reuse');
    const prior = this.#fromToken(id, 'refresh');
    requireValid(prior.clientId === clientId);
    await this.#ready(prior, 900_000);
    const result = this.vault.storage.transactionSync(() => {
      if (this.#replay(id)) return;
      const live = this.#fromToken(id, 'refresh');
      this.signals.check(live.clientId === clientId && live.rev === prior.rev, 'stale');
      this.vault.sql.exec("UPDATE broker_tokens SET kind='spent', expires=? WHERE id=?", live.absolute, id);
      return this.#tokens(live);
    });
    this.signals.check(result, 'refresh_reuse');
    return result;
  }

  revoke(clientId: string, raw: string) {
    this.vault.storage.transactionSync(() => {
      const token = this.vault.token(boundDigest(clientId, raw));
      if (token && token.kind !== 'redeemed') this.vault.retireGeneration(token);
    });
  }

  authenticate(access: string) {
    // MCP sends only a bearer. Resolve its pin from server-side records,
    // never from headers, clientInfo, user input or the identity provider.
    const legacy = digest(access);
    const id = this.vault.token(legacy) ? legacy : boundDigest(this.issuer + checkPath, access);
    const family = this.#fromToken(id, 'access');
    requireValid(boundDigest(family.clientId, access) === id);
    return this.#context(family, id);
  }

  approval(ticket: Ticket) {
    requireValid(this.options.approval && ticket.expires > Date.now());
    return this.#context(this.current(ticket.stamp), undefined, ticket.expires);
  }

  #context(family: Family, access?: string, expires?: number): Grant {
    const rights = this.#effective(family);
    const live = () => {
      const current = this.current(family);
      if (access) {
        const token = this.vault.token(access);
        requireValid(token?.kind === 'access' && token.lineage === family.lineage && token.generation === family.generation);
      } else requireValid(expires && expires > Date.now());
      return current;
    };
    const recheck = () => this.signals.check(live().credential.expiresAt > Date.now(), 'stale');
    if (access) recheck();
    return {
      ...stamp(family), policyVersion: this.policy.version,
      identity: { ...family.identity }, profileId: this.vault.profile(family.identity), rights,
      eligible: this.eligible(family.identity, rights.map(right => right.id)), recheck,
      approvalLink: ref => {
        requireValid(access && this.options.approval && ref && ref.length <= 512);
        recheck();
        this.vault.admit();
        const key = opaque();
        const expires = Date.now() + browserLifetime;
        this.vault.put('ticket', digest(key), { ...family, expires }, { stamp: stamp(family), ref, expires });
        return this.issuer + '/approve?ticket=' + key;
      },
      dispatch: async (id, prepare, claim) => {
        requireValid(rights.some(right => right.id === id));
        await this.#ready(live(), 30_000);
        const credential = live().credential;
        const start = prepare(credential.accessToken);
        this.vault.storage.transactionSync(() => {
          const current = live();
          requireValid(current.credential.expiresAt > Date.now() &&
            current.credential.accessToken === credential.accessToken &&
            this.#effective(current).some(right => right.id === id));
          if (claim) requireValid(claim() === undefined);
        });
        // Start in this turn while SQLite's output gate still orders the effect.
        const result = await start();
        recheck();
        return result;
      },
    };
  }
}
