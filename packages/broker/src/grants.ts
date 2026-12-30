import { checkPath, Denied, digest, opaque, requireValid, type Authorization } from './clients.ts';
import { hasWorkerPins, InteractionRequired, renew, type Credential, type EntraConfig, type Identity } from './entra.ts';
import { Signals, type Reason } from './signals.ts';
import { guid, policy, recordFormat, subject, Vault, workloadScope, type BrokerEnv, type Policy, type RecordBinding, type Token } from './state.ts';

// One Entra application and exactly the delegated permissions it grants.
export type Level = { id: string; clientId: string; scopes: readonly string[] };
export type Grant = {
  identity: Identity;
  clientId: string;
  lineage: string;
  generation: number;
  profileId: string;
  level: string;
  // What the person turned on. Undefined for a connection that approved everything in its level.
  selected?: readonly string[];
  scopes: readonly string[];
  recheck(): void;
  dispatch<T>(prepare: (bearer: string) => () => Promise<T>): Promise<T>;
  // One download of this target, or undefined when the person has too many unused links.
  link(target: unknown): { url: string; expires: number } | undefined;
};
type Summary = string | ((language: string | null) => string);
export type BrokerOptions = {
  signals?: Signals;
  name: string;
  audience: string;
  // Least access first. The first level also signs people in.
  levels: readonly Level[];
  // Invitations control membership only when the application offers the same levels to everyone.
  invitationOnly?: boolean;
  handle(request: Request, grant: Grant, report: (reason: Reason) => void): Promise<Response>;
  download?(target: unknown, grant: Grant, signal: AbortSignal): Promise<ReadableStream | null>;
  subtitle?: Summary;
  choiceAssets?: { css: string; js: string };
  // The level a submitted selection needs and the part of it to keep, or undefined when it is not valid.
  resolve(chosen: readonly string[]): { level: string; selected: readonly string[] } | undefined;
  // Options named choice. Details holds what the app says about itself, for people who want it. Empty follows a form with nothing chosen. Check is true for the operator's own two-hour connection.
  renderChoices(levels: readonly Level[], context: { language: string | null; check: boolean; empty: boolean; details: string }): string;
};

type Stamp = Pick<Grant, 'clientId' | 'lineage' | 'generation'>;
type Family = RecordBinding & Stamp & {
  identity: Identity;
  credential: Credential;
  absolute: number;
  app: string;
  selected?: readonly string[];
  policy: string;
  // The tokens that work now. Rows in broker_tokens are not authenticated and only find the connection.
  tokens: Pick<Token, 'id' | 'kind' | 'expires'>[];
};
type Offer = {
  auth: Authorization;
  identity: Identity;
  app: string;
  selected: readonly string[];
  policy: string;
  expires: number;
};
type Code = Offer & { credential: Credential; lineage: string };
type Link = { access: string; target: unknown };

const day = 86_400_000;
const checkLifetime = 2 * 60 * 60_000;
export const browserLifetime = 600_000;
const linkLifetime = 300_000;
const linkLimit = 64;
// Earlier access tokens that stay valid after a renewal or an upgrade. Keeps the sealed record small when a client renews without pause.
const accessLimit = 64;

function boundDigest(clientId: string, value: string) {
  return digest(JSON.stringify([clientId, value]));
}

function stamp({ clientId, lineage, generation }: Stamp): Stamp {
  return { clientId, lineage, generation };
}

// The newest come last.
const recentAccess = (tokens: Family['tokens']) =>
  tokens.filter(({ kind, expires }) => kind === 'access' && expires > Date.now()).slice(-accessLimit);

function issued(family: Family, token: Token | undefined, kind: 'access' | 'refresh') {
  return token?.kind === kind && token.lineage === family.lineage && token.generation === family.generation &&
    // An earlier build's record put back after the start has no list.
    family.tokens?.some(item => item.id === token.id && item.kind === kind && item.expires === token.expires);
}

export class Authority {
  readonly options: BrokerOptions;
  readonly vault: Vault;
  readonly signals: Signals;
  readonly #entra: Omit<EntraConfig, 'clientId'>;
  readonly policy: Policy;
  readonly version: string;
  readonly issuer: string;
  readonly #renewals = new Map<string, Promise<void>>();

  constructor(storage: DurableObjectStorage, env: BrokerEnv, options: BrokerOptions) {
    this.issuer = env.ISSUER;
    this.options = options;
    const { levels } = options;
    this.policy = policy(env, options.invitationOnly === true ? [...new Set(levels.flatMap(level => level.scopes))] : undefined);
    this.signals = options.signals ?? new Signals(storage);
    this.#entra = {
      signals: this.signals,
      redirectUri: this.issuer + '/oauth/callback',
      assertion: env.ENTRA_OIDC,
      assertionIssuer: env.ENTRA_OIDC_ISSUER,
      assertionSubject: env.ENTRA_OIDC_SUBJECT,
      tenants: Object.fromEntries(Object.entries(this.policy.tenants).map(([tid, tenant]) => [tid, tenant.scopes])),
      audience: options.audience,
    };
    // A first deployment can learn its Worker identity while invitations are closed.
    requireValid(typeof env.ENTRA_OIDC?.getToken === 'function');
    requireValid(hasWorkerPins(this.#entra) || (env.ENTRA_OIDC_ISSUER === undefined &&
      env.ENTRA_OIDC_SUBJECT === undefined && Object.values(this.policy.tenants).every(t => !t.invited.length)));
    const [first] = levels;
    const unique = (values: string[]) => new Set(values).size === values.length;
    requireValid(first && unique(levels.map(level => level.id)) && unique(levels.map(level => level.clientId)));
    for (const { clientId, scopes } of levels) {
      requireValid(typeof clientId === 'string' && guid.test(clientId) && scopes.length &&
        scopes.every(workloadScope) && unique(scopes.map(scope => scope.toLowerCase())));
    }
    for (const tenant of Object.values(this.policy.tenants)) {
      // An organization without the first level would have nothing to choose.
      requireValid(tenant.scopes.every(id => levels.some(level => level.scopes.includes(id))) &&
        first.scopes.every(id => tenant.scopes.includes(id)));
    }
    this.version = recordFormat + digest(JSON.stringify([this.policy,
      levels.map(({ id, clientId, scopes }) => [id, clientId, scopes]), env.ISSUER + checkPath]));
    this.vault = new Vault(storage, env, options.audience, this.signals);
    this.vault.reconcile(this.policy, this.version, id => this.#reconcile(id));
  }

  invited(identity: Identity) {
    const tenant = this.policy.tenants[identity.tid];
    this.signals.check(tenant && tenant.invited.includes(identity.oid), 'identity');
    return tenant;
  }

  // Only a stored application ID selects the application. A callback never does.
  config(app: string): EntraConfig {
    requireValid(this.#level(app));
    return { ...this.#entra, clientId: app };
  }

  #level(app: string) {
    return this.options.levels.find(level => level.clientId === app);
  }

  choices(identity: Identity) {
    const allowed = this.invited(identity).scopes;
    return this.options.levels.filter(level => level.scopes.every(scope => allowed.includes(scope)));
  }

  // The credential must hold exactly the permissions of a level this person may still use.
  #permits({ identity, app, credential }: Pick<Family, 'identity' | 'app' | 'credential'>) {
    const level = this.#level(app);
    const tenant = this.policy.tenants[identity.tid];
    return !!level && !!tenant?.invited.includes(identity.oid) && level.scopes.every(id => tenant.scopes.includes(id)) &&
      credential.scopes.length === level.scopes.length && level.scopes.every(id => credential.scopes.includes(id));
  }

  #allowed(family: Family) {
    return typeof family.clientId === 'string' && this.#permits(family);
  }

  #save(family: Family) {
    this.vault.put('family', family.lineage, family, family);
  }

  #reconcile(lineage: string) {
    const family = this.vault.read<Family>('family', lineage);
    if (!family) return;
    if (!this.#allowed(family)) return this.vault.invalidate(lineage);
    if (family.policy === this.version) return;
    // Every build seals its own marker into each connection when it starts, so the marker tells who sealed this one last.
    // Token rows are taken as stored only after a build that did not seal them.
    let { tokens } = family;
    if (!family.policy.startsWith(recordFormat)) {
      const stored = this.vault.storedTokens(family);
      tokens = [...recentAccess(stored), ...stored.filter(({ kind }) => kind === 'refresh')];
    }
    this.#save({ ...family, tokens, policy: this.version });
  }

  #current(expected: Stamp) {
    this.vault.checkPolicy(this.version);
    const family = this.vault.read<Family>('family', expected.lineage);
    this.signals.check(family &&
      family.clientId === expected.clientId && family.generation === expected.generation &&
      family.policy === this.version && family.absolute > Date.now() && this.#allowed(family), 'stale');
    return family;
  }

  #fromToken(id: string, kind: 'access' | 'refresh') {
    const token = this.vault.token(id);
    this.signals.check(token?.kind === kind, 'stale');
    const family = this.vault.read<Family>('family', token.lineage);
    this.signals.check(family && issued(family, token, kind), 'stale');
    return this.#current(family);
  }

  #checkConsent(offer: Offer, credential: Credential) {
    this.vault.checkPolicy(this.version);
    this.signals.check(offer.expires > Date.now() && offer.policy === this.version, 'stale');
    requireValid(credential.expiresAt > Date.now() && this.#permits({ ...offer, credential }));
  }

  issue(offer: Offer, credential: Credential) {
    this.#checkConsent(offer, credential);
    const code = opaque();
    const lineage = opaque();
    const expires = Math.min(Date.now() + 60_000, credential.expiresAt, offer.expires);
    requireValid(expires > Date.now());
    this.vault.admit();
    this.vault.put('code', boundDigest(offer.auth.clientId, code),
      { lineage, generation: 1, subject: subject(offer.identity), expires },
      { ...offer, expires, credential, lineage });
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
    const accessId = digest(access_token);
    const refreshId = boundDigest(family.clientId, refresh_token);
    family.tokens = [
      ...recentAccess(family.tokens),
      { id: accessId, kind: 'access', expires: accessExpiry },
      { id: refreshId, kind: 'refresh', expires: family.expires },
    ];
    this.#save(family);
    this.vault.recordToken('access', accessId, family, accessExpiry);
    this.vault.recordToken('refresh', refreshId, family, family.expires);
    const recheck = () => {
      const current = this.#fromToken(accessId, 'access');
      requireValid(current.clientId === family.clientId && current.lineage === family.lineage && current.generation === family.generation &&
        current.credential.expiresAt > Date.now() && issued(current, this.vault.token(refreshId), 'refresh'));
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
      this.vault.sql.exec('DELETE FROM broker_records WHERE id=?', id);
      const family: Family = {
        clientId, lineage: offer.lineage, generation: 1,
        app: offer.app, selected: offer.selected, policy: this.version,
        subject: subject(offer.identity), identity: offer.identity, credential: offer.credential,
        absolute: Date.now() + (clientId === this.issuer + checkPath ? checkLifetime : 90 * day), expires: 0,
        tokens: [],
      };
      this.vault.recordToken('redeemed', proof, family, family.absolute);
      return this.#tokens(family);
    });
    this.signals.check(result, 'code_reuse');
    return result;
  }

  #renewing(family: Family) {
    const current = this.vault.read<Family>('family', family.lineage);
    this.signals.check(current && current.generation === family.generation &&
      current.credential.refreshToken === family.credential.refreshToken, 'stale');
    return this.#current(current);
  }

  async #renew(family: Family) {
    const { identity, credential } = family;
    const { scopes } = credential;
    try {
      const renewed = await renew(this.config(family.app), identity, credential, scopes, () => {
        this.#renewing(family);
      });
      this.vault.storage.transactionSync(() => {
        const live = this.#renewing(family);
        const next = { ...live, credential: renewed };
        requireValid(renewed.expiresAt > Date.now() && this.#allowed(next));
        this.#save(next);
      });
      this.signals.count('renewed');
    } catch (error) {
      if (error instanceof InteractionRequired) {
        this.vault.storage.transactionSync(() => this.vault.invalidate(this.#renewing(family).lineage));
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
      const token = this.vault.token(boundDigest(clientId, raw)) ?? this.vault.token(digest(raw));
      if (!token || token.kind === 'redeemed') return;
      if (this.vault.read<Family>('family', token.lineage)?.clientId === clientId) this.vault.retireGeneration(token);
    });
  }

  authenticate(access: string): Grant {
    // MCP sends only a bearer. Resolve its client from server-side records,
    // never from headers, clientInfo, user input or the identity provider.
    return this.#grant(digest(access));
  }

  // A link works once, under the access token that created it.
  open(value: string) {
    const { target, access } = this.vault.consume<Link>('download', digest(value), () => {});
    return { target, grant: this.#grant(access) };
  }

  #grant(id: string): Grant {
    const family = this.#fromToken(id, 'access');
    const live = () => {
      const current = this.#current(family);
      requireValid(issued(current, this.vault.token(id), 'access'));
      return current;
    };
    const recheck = () => this.signals.check(live().credential.expiresAt > Date.now(), 'stale');
    recheck();
    return {
      ...stamp(family), profileId: this.vault.profile(family.identity),
      identity: { ...family.identity, nickname: this.invited(family.identity).label?.trim() },
      level: this.#level(family.app)!.id, selected: family.selected,
      get scopes() { return Object.freeze(live().credential.scopes); },
      recheck,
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
      link: target => {
        recheck();
        const { lineage, generation, subject } = family;
        const { count } = this.vault.sql.exec<{ count: number }>(
          "SELECT count(*) AS count FROM broker_records WHERE subject=? AND kind='download' AND expires>?", subject, Date.now()).one();
        if (count >= linkLimit) return;
        const value = opaque();
        const expires = Math.min(Date.now() + linkLifetime, this.vault.token(id)!.expires);
        this.vault.put('download', digest(value), { lineage, generation, subject, expires }, { access: id, target } satisfies Link);
        return { url: this.issuer + '/download/' + value, expires };
      },
    };
  }
}
