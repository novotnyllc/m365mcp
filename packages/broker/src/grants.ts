import { checkPath, client, Denied, digest, opaque, pinnedName, requireValid, type Authorization, type ClientName } from './clients.ts';
import { hasWorkerPins, InteractionRequired, renew, type Credential, type EntraConfig, type Identity } from './entra.ts';
import { Signals } from './signals.ts';
import { policy, subject, Vault, workloadScope, type BrokerEnv, type Policy, type RecordBinding } from './state.ts';

export type Scope = { id: string; label: string; description: string };
export type Grant = {
  identity: Identity;
  clientId: string;
  lineage: string;
  generation: number;
  profileId: string;
  scopes: readonly string[];
  recheck(): void;
  dispatch<T>(prepare: (bearer: string) => () => Promise<T>): Promise<T>;
};
type Summary = string | ((language: string | null) => string);
export type BrokerOptions = {
  signals?: Signals;
  name: string;
  audience: string;
  scopes: readonly Scope[];
  handle(request: Request, grant: Grant): Promise<Response>;
  subtitle?: Summary;
  describeChoice?(scope: Scope, language: string | null): Pick<Scope, 'label' | 'description'>;
  choiceAssets?: { css: string; js: string };
  renderChoices?(identity: Identity, scopes: readonly Scope[], context: {
    clientName: ClientName; selected: readonly string[]; prior: readonly string[]; language: string | null;
  }): string;
};

export type Stamp = Pick<Grant, 'clientId' | 'lineage' | 'generation'>;
type Family = RecordBinding & Stamp & {
  identity: Identity;
  credential: Credential;
  absolute: number;
  format: 'scope-v1';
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

export function stamp({ clientId, lineage, generation }: Stamp): Stamp {
  return { clientId, lineage, generation };
}

export class Authority {
  readonly options: BrokerOptions;
  readonly vault: Vault;
  readonly signals: Signals;
  readonly entra: EntraConfig;
  readonly policy: Policy;
  readonly version: string;
  readonly issuer: string;
  readonly #catalog: readonly Scope[];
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
      tenants: Object.fromEntries(Object.entries(this.policy.tenants).map(([tid, tenant]) => [tid, tenant.scopes])),
      audience: options.audience,
    };
    // A first deployment can learn its Worker identity while invitations are closed.
    requireValid(typeof env.ENTRA_OIDC?.getToken === 'function');
    requireValid(hasWorkerPins(this.entra) || (env.ENTRA_OIDC_ISSUER === undefined &&
      env.ENTRA_OIDC_SUBJECT === undefined && Object.values(this.policy.tenants).every(t => !t.invited.length)));
    this.#catalog = options.scopes.map(({ id, label, description }) => Object.freeze({ id, label, description }));
    const ids = this.#catalog.map(scope => scope.id);
    requireValid(ids.every(workloadScope) && new Set(ids.map(id => id.toLowerCase())).size === ids.length);
    for (const tenant of Object.values(this.policy.tenants)) {
      requireValid(tenant.scopes.every(id => ids.includes(id)));
    }
    this.version = 'scope-v1:' + digest(JSON.stringify([this.policy, ids, env.ISSUER + checkPath]));
    this.vault = new Vault(storage, env, options.audience, this.signals);
    this.vault.reconcile(this.policy, this.version, id => this.#reconcile(id));
  }

  invited(identity: Identity) {
    const tenant = this.policy.tenants[identity.tid];
    this.signals.check(tenant && tenant.invited.includes(identity.oid), 'identity');
    return tenant;
  }

  choices(identity: Identity) {
    const allowed = this.invited(identity).scopes;
    return this.#catalog.filter(scope => allowed.includes(scope.id));
  }

  selection(identity: Identity, selected: readonly string[]) {
    const ids = new Set(selected);
    requireValid(ids.size === selected.length);
    const scopes = this.choices(identity).filter(scope => ids.has(scope.id));
    requireValid(scopes.length === ids.size);
    return scopes;
  }

  #allowed(family: Family) {
    if (family.format !== 'scope-v1' || !pinnedName(family.clientId, this.issuer)) return false;
    const { tid, oid } = family.identity;
    const tenant = this.policy.tenants[tid];
    const { scopes } = family.credential;
    return tenant?.invited.includes(oid) && scopes.length &&
      scopes.every(id => tenant.scopes.includes(id));
  }

  #save(family: Family) {
    this.vault.put('family', family.lineage, family, family);
  }

  #reconcile(lineage: string) {
    const family = this.vault.read<Family>('family', lineage);
    if (!family) return;
    if (!this.#allowed(family)) return this.vault.invalidate(lineage, 'retire');
    if (family.policy !== this.version) this.#save({ ...family, policy: this.version });
  }

  current(expected: Stamp, reason: 'stale' | 'replacement' = 'stale') {
    this.vault.checkPolicy(this.version);
    const family = this.vault.read<Family>('family', expected.lineage);
    this.signals.check(family && pinnedName(family.clientId, this.issuer) &&
      family.clientId === expected.clientId && family.generation === expected.generation &&
      family.policy === this.version && family.absolute > Date.now() && this.#allowed(family), reason);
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

  validateOffer(offer: Offer) {
    this.vault.checkPolicy(this.version);
    this.signals.check(offer.expires > Date.now() && offer.policy === this.version, 'stale');
    requireValid(pinnedName(offer.auth.clientId, this.issuer) &&
      (!offer.prior || offer.prior.clientId === offer.auth.clientId) &&
      (!offer.retired || offer.retired.clientId === offer.auth.clientId));
    if (offer.prior) this.signals.check(this.current(offer.prior, 'replacement').subject === subject(offer.identity), 'identity');
    if (offer.retired) {
      const pending = this.vault.read<Replacement>('replacement', offer.retired.lineage);
      this.signals.check(pending && pending.prior.clientId === offer.auth.clientId && pending.prior.generation === offer.retired.generation &&
        pending.subject === subject(offer.identity), 'replacement');
    }
    return this.selection(offer.identity, offer.selected);
  }

  // Confirmed reductions survive cancellation, failed consent and failed code redemption.
  save(offer: Offer): Offer | undefined {
    return this.vault.storage.transactionSync(() => {
      this.validateOffer(offer);
      if (!offer.prior) return offer.selected.length ? offer : undefined;
      const family = this.current(offer.prior);
      if (family.credential.scopes.every(id => offer.selected.includes(id))) return offer;
      // An opaque bearer cannot be narrowed in place. Stop the old connection
      // before requesting its replacement, including when only one scope is lost.
      if (offer.selected.length) {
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
      this.vault.invalidate(family.lineage, 'retire');
      return undefined;
    });
  }

  cancelReplacement(stamp: Stamp) {
    this.vault.storage.transactionSync(() => {
      const pending = this.vault.read<Replacement>('replacement', stamp.lineage);
      if (pending?.prior.generation === stamp.generation && pending.prior.clientId === stamp.clientId) {
        this.vault.invalidate(stamp.lineage, 'retire');
      }
    });
  }

  #checkConsent(offer: Offer, credential: Credential) {
    const scopes = this.validateOffer(offer);
    requireValid(credential.expiresAt > Date.now() && scopes.length && scopes.length === credential.scopes.length &&
      scopes.every(scope => credential.scopes.includes(scope.id)));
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
      this.#checkConsent(offer, offer.credential);
      const conflict = (offer.prior || offer.retired) && this.vault.competingCode(offer.lineage, id);
      if (offer.prior || offer.retired) this.vault.invalidate(offer.lineage, 'replace');
      this.vault.sql.exec('DELETE FROM broker_records WHERE id=?', id);
      const family: Family = {
        clientId, lineage: offer.lineage, generation: (offer.prior?.generation ?? offer.retired?.generation ?? 0) + 1,
        format: 'scope-v1', policy: this.version,
        subject: subject(offer.identity), identity: offer.identity, credential: offer.credential,
        absolute: Date.now() + (clientId === client ? 90 * day : checkLifetime), expires: 0,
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
    const scopes = credential.scopes;
    try {
      const renewed = await renew(this.entra, identity, credential, scopes, () => {
        this.#renewing(family);
      });
      this.vault.storage.transactionSync(() => {
        const live = this.#renewing(family);
        requireValid(renewed.expiresAt > Date.now() && renewed.scopes.length === scopes.length &&
          scopes.every(scope => renewed.scopes.includes(scope)));
        this.#save({ ...live, credential: renewed });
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
      this.signals.check(live.clientId === clientId && live.generation === prior.generation && live.lineage === prior.lineage, 'stale');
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

  authenticate(access: string): Grant {
    // MCP sends only a bearer. Resolve its pin from server-side records,
    // never from headers, clientInfo, user input or the identity provider.
    const legacy = digest(access);
    const id = this.vault.token(legacy) ? legacy : boundDigest(this.issuer + checkPath, access);
    const family = this.#fromToken(id, 'access');
    requireValid(boundDigest(family.clientId, access) === id);
    const live = () => {
      const current = this.current(family);
      const token = this.vault.token(id);
      requireValid(token?.kind === 'access' && token.lineage === family.lineage && token.generation === family.generation);
      return current;
    };
    const recheck = () => this.signals.check(live().credential.expiresAt > Date.now(), 'stale');
    recheck();
    return {
      ...stamp(family), profileId: this.vault.profile(family.identity),
      identity: { ...family.identity, nickname: this.invited(family.identity).label?.trim() },
      scopes: Object.freeze([...family.credential.scopes]), recheck,
      dispatch: async prepare => {
        await this.#ready(live(), 30_000);
        const credential = live().credential;
        const start = prepare(credential.accessToken);
        const current = live();
        requireValid(current.credential.expiresAt > Date.now() && current.credential.accessToken === credential.accessToken);
        const result = await start();
        recheck();
        return result;
      },
    };
  }
}
