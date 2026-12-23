import { messages, type Messages } from './messages.ts';
import { escape, screen } from './screen.ts';
import { authorization, checkPath, digest, form, opaque, parameters, required,
  requireValid, type Authorization } from './clients.ts';
import { authorizeUrl, redeem, type Identity, type Leg } from './entra.ts';
import { Authority, browserLifetime, type Scope } from './grants.ts';
import { subject } from './state.ts';

type Stage = 'identity' | 'choices' | 'delegated';
type Page = {
  stage: Stage;
  auth: Authorization;
  expires: number;
  identity?: Identity;
  leg?: Leg;
  verifier?: string;
};
type Pending = Page & { cookieHash: string; policy: string };

function picker(choices: readonly Scope[], text: Messages) {
  const options = choices.map(r => `<li><label class="option">
    <input type="checkbox" name="scope" value="${escape(r.id)}">
    <span><strong>${escape(r.label)}</strong><span>${escape(r.description)}</span>
    <code>${escape(r.id)}</code></span></label></li>`);
  return options.length
    ? `<p>${escape(text.choiceHelp)}</p><ul class="options">${options.join('')}</ul>`
    : `<p>${text.empty}</p>`;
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
  #name?: string;
  readonly url: URL;
  release?: () => void;
  expiredCallbackCookie?: string;

  constructor(authority: Authority, request: Request, url: URL) {
    this.authority = authority;
    this.request = request;
    this.url = url;
    this.language = request.headers.get('Accept-Language');
  }

  get #clientName() {
    requireValid(this.#name);
    return this.#name;
  }

  get text() {
    return messages(this.language, this.#clientName);
  }

  #save(page: Page, key: string, response: Response) {
    const { vault, version } = this.authority;
    vault.checkPolicy(version);
    const secret = opaque();
    const seconds = Math.floor((page.expires - Date.now()) / 1000);
    requireValid(seconds > 0);
    const owner = page.identity ? subject(page.identity) : '';
    vault.admit(!owner);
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
    requireValid(cookies.length === 1 && secret);
    this.authority.vault.checkPolicy(this.authority.version);
    const page = this.authority.vault.consume<Pending>('browser', digest(key), item => {
      requireValid(item.policy === this.authority.version && item.cookieHash === digest(secret) &&
        callback === (item.stage === 'identity' || item.stage === 'delegated'));
    });
    this.#name = page.auth.clientName;
    requireValid(this.#name);
    return page;
  }

  async start() {
    requireValid(this.request.method === 'GET', 'client_request');
    const { vault, issuer } = this.authority;
    vault.admit(true);
    const auth = await authorization(this.url.searchParams, issuer, id => vault.client(id, issuer));
    return this.#login({ stage: 'identity', auth, expires: Date.now() + browserLifetime });
  }

  #login(page: Page, scopes?: readonly string[]) {
    const verifier = opaque();
    const leg: Leg = {
      state: opaque(), nonce: opaque(), challenge: digest(verifier),
      identity: scopes ? page.identity : undefined, scopes: scopes ?? [],
    };
    const url = authorizeUrl(this.authority.entra, leg);
    return this.#save({ ...page, stage: scopes ? 'delegated' : 'identity', leg, verifier },
      leg.state, redirect(url));
  }

  #describe(scopes: readonly Scope[]) {
    const { describeChoice } = this.authority.options;
    return scopes.map(scope => {
      if (!describeChoice) return scope;
      const { label, description } = describeChoice(scope, this.language);
      return { ...scope, label, description };
    });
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
    const choices = this.authority.choices(identity);
    const html = renderChoices?.(identity, choices, {
      language: this.language, clientName: this.#clientName,
    });
    const content = html === undefined ? picker(this.#describe(choices), this.text)
      : `<div class="picker">${html}</div>`;
    const text = this.text;
    const warning = auth.clientId === this.authority.issuer + checkPath
      ? `<p class="warning">${text.checkWarning}</p>` : `<p>${escape(text.own)}</p>`;
    const details = `<details><summary>${text.details}</summary><dl>
      <dt>${text.client}</dt><dd><bdi>${escape(auth.clientId)}</bdi></dd>
      <dt>${text.service}</dt><dd>${escape(this.authority.options.audience)}</dd>
      <dt>${text.address}</dt><dd>${escape(auth.redirect)}</dd>
      <dt>${text.scope}</dt><dd>mcp</dd>
      <dt>${text.identityScopes}</dt><dd>openid, profile, offline_access</dd>
    </dl></details>`;
    const alert = empty ? `<p role="alert" class="warning">${text.noneHelp}</p>` : '';
    const csrf = opaque();
    const clientName = this.#clientName;
    const nickname = this.authority.invited(identity).label?.trim();
    return this.#save({ stage: 'choices', auth, identity, expires }, csrf, screen({
      stage: 'choices', title: text.choose, name, subtitle, clientName, identity: { ...identity, nickname },
      content: warning + alert + content + `<p>${text.offline}</p>` + details,
      form: { csrf, label: choices.length ? text.connect : undefined, redirect: auth.redirect },
      assets: choiceAssets, language: this.language,
    }));
  }

  async post() {
    requireValid(this.request.headers.get('Origin') === this.authority.issuer && !this.url.search);
    const params = parameters(await form(this.request), ['csrf', 'decision', 'scope'], 'scope');
    const key = required(params, 'csrf');
    const page = this.#take(key, false);
    const { auth, stage, expires, identity } = page;
    const decision = required(params, 'decision');
    requireValid(stage === 'choices' && identity);
    requireValid(decision === 'cancel' || decision === 'allow');
    const selected = params.getAll('scope');
    let response: Response;
    if (decision === 'cancel') {
      response = this.#finish(auth);
    } else if (!selected.length) {
      response = this.#choices(auth, identity, expires, true);
    } else {
      this.authority.selection(identity, selected);
      response = this.#login({ stage, auth, identity, expires }, selected);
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
    const { leg, verifier, auth, expires } = page;
    requireValid(leg && leg.state === key && verifier);
    // Expire only the cookie that proved this consumed transaction. Provider
    // declines and token failures use the same final response path as success.
    this.expiredCallbackCookie = cookie(key, '', 0);
    if (params.has('error')) {
      requireValid(!params.has('code'));
      return this.#finish(auth);
    }
    const { identity, credential } = await redeem(this.authority.entra, leg, required(params, 'code'), verifier, params.get('iss'));
    this.authority.signals.check(expires > Date.now(), 'stale');
    this.authority.invited(identity);
    let response: Response;
    if (page.stage === 'identity') {
      response = this.#choices(auth, identity, expires);
    } else {
      this.authority.signals.check(credential && page.identity && subject(page.identity) === subject(identity), 'identity');
      const code = this.authority.issue({ auth, identity, selected: leg.scopes, expires, policy: page.policy }, credential);
      response = this.#finish(auth, code);
    }
    return response;
  }
}
