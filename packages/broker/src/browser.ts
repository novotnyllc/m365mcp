import { messages } from './messages.ts';
import { escape, screen } from './screen.ts';
import { authorization, checkPath, digest, form, opaque, parameters, required,
  requireValid, type Authorization } from './clients.ts';
import { authorizeUrl, redeem, type Identity, type Leg } from './entra.ts';
import { Authority, browserLifetime, type Level } from './grants.ts';
import { subject } from './state.ts';

type Stage = 'identity' | 'choices' | 'delegated';
type Page = {
  stage: Stage;
  auth: Authorization;
  expires: number;
  app?: string;
  selected?: readonly string[];
  identity?: Identity;
  leg?: Leg;
  verifier?: string;
};
type Pending = Page & { cookieHash: string; policy: string };

// What the app says about itself and where it returns. Few people can judge these, so they stay out of the way.
function technical({ label, host, redirect }: Authorization, { tid, oid }: Identity, text: ReturnType<typeof messages>) {
  const row = (name: string, value: string) => `<dt>${name}</dt><dd><bdi dir="ltr">${escape(value)}</bdi></dd>`;
  return '<dl>' + row(text.appName, label || text.unnamed) + (host ? row(text.metadata, host) : '') + row(text.returns, redirect) +
    row(text.tenant, tid) + row(text.account, oid) + '</dl>';
}

function redirect(location: string) {
  return new Response(null, { status: 303, headers: { Location: location } });
}

function cookieName(key: string) { return '__Host-mcp-' + key.slice(0, 20); }
function cookie(key: string, value: string, seconds: number) {
  return `${cookieName(key)}=${value}; Path=/; Max-Age=${seconds}; Secure; HttpOnly; SameSite=Lax`;
}

// One instance per incoming request. The browser carries no account or redirect authority.
export class Browser {
  readonly authority: Authority;
  readonly request: Request;
  readonly language: string | null;
  readonly url: URL;
  release?: () => void;
  expiredCallbackCookie?: string;

  constructor(authority: Authority, request: Request, url: URL) {
    this.authority = authority;
    this.request = request;
    this.url = url;
    this.language = request.headers.get('Accept-Language');
  }

  get text() {
    return messages(this.language);
  }

  // Cloudflare sets this header at its edge. Clients control the other address headers.
  #source() {
    return this.authority.vault.source(this.request.headers.get('CF-Connecting-IP'));
  }

  #save(page: Page, key: string, response: Response) {
    const { vault, version } = this.authority;
    vault.checkPolicy(version);
    const secret = opaque();
    const seconds = Math.floor((page.expires - Date.now()) / 1000);
    requireValid(seconds > 0);
    const owner = page.identity ? subject(page.identity) : this.#source();
    vault.admit(page.identity ? undefined : owner);
    vault.put('browser', digest(key), {
      lineage: digest(key), generation: 0,
      subject: owner,
      expires: page.expires,
    }, { ...page, cookieHash: digest(secret), policy: version });
    response.headers.append('Set-Cookie', cookie(key, secret, seconds));
    return response;
  }

  #take(key: string, callback: boolean) {
    requireValid(/^[\w-]{43}$/.test(key));
    const prefix = cookieName(key) + '=';
    const cookies = (this.request.headers.get('Cookie') ?? '').split(/;\s*/).filter(pair => pair.startsWith(prefix));
    const secret = cookies[0]?.slice(prefix.length);
    requireValid(cookies.length === 1 && secret, 'cookie');
    this.authority.vault.checkPolicy(this.authority.version);
    const page = this.authority.vault.consume<Pending>('browser', digest(key), item => {
      requireValid(item.policy === this.authority.version && item.cookieHash === digest(secret) &&
        callback === (item.stage === 'identity' || item.stage === 'delegated'));
    });
    return page;
  }

  async start() {
    // A browser names what it loads and why. Images, frames and prefetches on other pages may not use up a person's sign-ins.
    const { method, headers } = this.request;
    requireValid(method === 'GET' && (headers.get('Sec-Fetch-Dest') ?? 'document') === 'document' &&
      !headers.get('Sec-Purpose')?.includes('prefetch'), 'client_request');
    const { vault, issuer } = this.authority;
    const source = this.#source();
    vault.admit(source);
    const auth = await authorization(this.url.searchParams, issuer, id => vault.client(id, issuer, source));
    return this.#login({ stage: 'identity', auth, expires: Date.now() + browserLifetime });
  }

  // Without a chosen level this only identifies the person, and can never create a connection.
  #login(page: Page, level?: Level) {
    const scopes = level?.scopes;
    const app = (level ?? this.authority.options.levels[0]!).clientId;
    const verifier = opaque();
    const leg: Leg = {
      state: opaque(), nonce: opaque(), challenge: digest(verifier),
      identity: scopes ? page.identity : undefined, scopes: scopes ?? [],
    };
    const url = authorizeUrl(this.authority.config(app), leg);
    return this.#save({ ...page, stage: scopes ? 'delegated' : 'identity', app, leg, verifier },
      leg.state, redirect(url));
  }

  #finish(auth: Authorization, code?: string) {
    const params = new URLSearchParams({ iss: this.authority.issuer });
    if (auth.state !== undefined) params.set('state', auth.state);
    if (code) params.set('code', code);
    else params.set('error', 'access_denied');
    return redirect(auth.redirect + (auth.redirect.includes('?') ? '&' : '?') + params);
  }

  #choices(auth: Authorization, identity: Identity, expires: number, empty = false) {
    const { name, subtitle, choiceAssets, renderChoices } = this.authority.options;
    const { text, language } = this;
    const check = auth.clientId === this.authority.issuer + checkPath;
    const csrf = opaque();
    const nickname = this.authority.invited(identity).label?.trim();
    return this.#save({ stage: 'choices', auth, identity, expires }, csrf, screen({
      stage: 'choices', title: text.choose, name, subtitle, identity: { ...identity, nickname }, language,
      lead: check ? text.startCheck : text.start,
      content: renderChoices(this.authority.choices(identity), { language, check, empty, details: technical(auth, identity, text) }),
      form: { csrf }, assets: choiceAssets,
    }));
  }

  async post() {
    requireValid(this.request.headers.get('Origin') === this.authority.issuer && !this.url.search, 'consent');
    const params = parameters(await form(this.request), ['csrf', 'decision', 'choice'], 'choice');
    const key = required(params, 'csrf');
    const page = this.#take(key, false);
    const { auth, stage, expires, identity } = page;
    const decision = required(params, 'decision');
    requireValid(stage === 'choices' && identity && (decision === 'cancel' || decision === 'allow'), 'consent');
    let response: Response;
    if (decision === 'cancel') {
      response = this.#finish(auth);
    } else {
      const chosen = params.getAll('choice');
      const wanted = new Set(chosen).size === chosen.length ? this.authority.options.resolve(chosen) : undefined;
      const level = this.authority.choices(identity).find(({ id }) => id === wanted?.level);
      requireValid(!chosen.length || (wanted && level), 'consent');
      response = wanted && level ? this.#login({ stage, auth, identity, expires, selected: wanted.selected }, level)
        : this.#choices(auth, identity, expires, true);
    }
    response.headers.append('Set-Cookie', cookie(key, '', 0));
    return response;
  }

  async callback() {
    requireValid(this.request.method === 'GET');
    const params = parameters(this.url.searchParams, ['state', 'code', 'iss', 'session_state', 'error',
      'error_description', 'error_uri', 'error_subcode']);
    const key = required(params, 'state');
    const page = this.#take(key, true);
    const { leg, verifier, auth, expires, app, selected } = page;
    requireValid(app && leg && leg.state === key && verifier);
    // Expire only the cookie that proved this consumed transaction. Provider
    // declines and token failures use the same final response path as success.
    this.expiredCallbackCookie = cookie(key, '', 0);
    if (params.has('error')) {
      requireValid(!params.has('code'));
      return this.#finish(auth);
    }
    const { identity, credential } = await redeem(this.authority.config(app), leg, required(params, 'code'), verifier, params.get('iss'));
    this.authority.signals.check(expires > Date.now(), 'stale');
    this.authority.invited(identity);
    let response: Response;
    if (page.stage === 'identity') {
      response = this.#choices(auth, identity, expires);
    } else {
      this.authority.signals.check(credential && selected && page.identity && subject(page.identity) === subject(identity), 'identity');
      const code = this.authority.issue({ auth, identity, app, selected, expires, policy: page.policy }, credential);
      response = this.#finish(auth, code);
    }
    return response;
  }
}
