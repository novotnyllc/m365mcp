import { messages, type Messages } from './messages.ts';
import { escape, screen, wantsHTML } from './screen.ts';
import { authorization, checkName, pinnedName, type ClientName, digest, form, opaque, parameters, required,
  requireValid, type Authorization } from './clients.ts';
import { authorizeUrl, redeem, type Identity, type Leg } from './entra.ts';
import { Authority, browserLifetime, type Offer, type Scope, type Stamp } from './grants.ts';
import { subject } from './state.ts';

type Connect = {
  auth: Authorization;
  prior?: Stamp;
  retired?: Stamp;
  recorded?: { removed: string[]; revoked: boolean };
};
type Stage = 'identity' | 'choices' | 'delegated';
type Page = {
  stage: Stage;
  intent: Connect;
  expires: number;
  identity?: Identity;
  selected?: string[];
  leg?: Leg;
  verifier?: string;
};
type Pending = Page & { cookieHash: string; policy: string };

function picker(choices: readonly Scope[], selected: readonly string[], text: Messages) {
  const options = choices.map(r => `<li><label class="option">
    <input type="checkbox" name="scope" value="${escape(r.id)}"${selected.includes(r.id) ? ' checked' : ''}>
    <span><strong>${escape(r.label)}</strong><span>${escape(r.description)}</span>
    <code>${escape(r.id)}</code></span></label></li>`);
  return options.length
    ? `<p>${text.choiceHelp}</p><ul class="options">${options.join('')}</ul>`
    : `<p>${text.empty}</p>`;
}

function redirect(location: string) {
  return new Response(null, { status: 303, headers: { Location: location } });
}

function cookieName(key: string) { return '__Host-mcp-' + key.slice(0, 20); }
function cookie(key: string, value: string, seconds: number) {
  return `${cookieName(key)}=${value}; Path=/; Max-Age=${seconds}; Secure; HttpOnly; SameSite=Lax`;
}

function offer(page: Pending): Offer {
  const { intent, identity, selected, expires } = page;
  requireValid(identity && selected);
  return { auth: intent.auth, prior: intent.prior, retired: intent.retired, identity, selected, expires, policy: page.policy };
}

// One instance per incoming request. The browser carries no account or redirect authority.
export class Browser {
  readonly authority: Authority;
  readonly request: Request;
  readonly language: string | null;
  #name?: ClientName;
  readonly url: URL;
  release?: () => void;
  expiredCallbackCookie?: string;

  constructor(authority: Authority, request: Request, url: URL) {
    this.authority = authority;
    this.request = request;
    this.url = url;
    this.language = request.headers.get('Accept-Language');
  }

  #identify(clientId: string) {
    this.#name = pinnedName(clientId, this.authority.issuer);
    requireValid(this.#name);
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
    const stamp = page.intent.prior;
    const prior = stamp && this.authority.current(stamp);
    const retired = page.intent.retired;
    const secret = opaque();
    const seconds = Math.floor((page.expires - Date.now()) / 1000);
    requireValid(seconds > 0);
    const owner = prior?.subject ?? (page.identity ? subject(page.identity) : '');
    vault.admit(!owner);
    vault.put('browser', digest(key), {
      lineage: prior?.lineage ?? retired?.lineage ?? digest(key),
      generation: prior?.generation ?? retired?.generation ?? 0,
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
    const page = this.authority.vault.consume<Pending>('browser', digest(key), item => {
      requireValid(item.policy === this.authority.version && item.cookieHash === digest(secret) &&
        callback === (item.stage === 'identity' || item.stage === 'delegated'));
    });
    const stamp = page.intent.prior;
    const clientId = page.intent.auth.clientId;
    this.#identify(clientId);
    if (stamp) requireValid(this.authority.current(stamp).clientId === clientId);
    if (page.intent.retired) this.authority.validateOffer(offer(page));
    return page;
  }

  #form(page: Page, title: string, content: string, label?: string) {
    const { stage, intent } = page;
    requireValid(stage !== 'identity' && stage !== 'delegated');
    const { name, subtitle, choiceAssets } = this.authority.options;
    const csrf = opaque();
    const bound = intent.prior;
    const profile = page.identity && bound && this.authority.current(bound).identity;
    const identity = page.identity && {
      ...page.identity,
      name: page.identity.name || profile?.name || '',
      email: page.identity.email || profile?.email,
      nickname: this.authority.invited(page.identity).label?.trim() || profile?.nickname,
    };
    return this.#save(page, csrf, screen({
      stage, title, name, subtitle, content, identity, clientName: this.#clientName,
      form: {
        csrf, label, disconnect: !!bound,
        redirect: intent.auth.redirect,
      },
      assets: choiceAssets, language: this.language,
    }));
  }

  start(priorAccess?: string) {
    const { issuer } = this.authority;
    requireValid(this.request.method === 'GET');
    const auth = authorization(this.url.searchParams, issuer);
    this.#identify(auth.clientId);
    const prior = priorAccess === undefined ? undefined : this.authority.predecessor(auth.clientId, priorAccess);
    return this.#login({ stage: 'identity', intent: { auth, prior }, expires: Date.now() + browserLifetime });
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

  #finish(intent: Connect, code?: string) {
    const text = this.text;
    const { name, subtitle } = this.authority.options;
    const language = this.language;
    if (intent.retired && !code) this.authority.cancelReplacement(intent.retired);
    const params = new URLSearchParams({ state: intent.auth.state, iss: this.authority.issuer });
    if (code) params.set('code', code);
    else params.set('error', 'access_denied');
    const destination = intent.auth.redirect + '?' + params;
    // Only a confirmed reduction may produce a receipt. Keep successful codes on the redirect path.
    if (!code && intent.recorded && wantsHTML(this.request)) {
      const { removed, revoked } = intent.recorded;
      return screen({
        stage: 'outcome', clientName: this.#clientName, name, subtitle, language, title: text.revoked,
        content: `<p>${text.ended}</p>
          ${revoked ? '' : `<p>${text.noAdditions}</p>`}
          <p>${text.finish}</p>
          <a class="return" href="${escape(destination)}" rel="noreferrer noopener" referrerpolicy="no-referrer">${text.return}</a>
          <h2>${text.removed}</h2><p><code>${escape(removed.join(', '))}</code></p>`,
      });
    }
    return redirect(destination);
  }

  #choices(intent: Connect, identity: Identity, expires: number, empty = false) {
    const prior = intent.prior && this.authority.current(intent.prior);
    this.authority.signals.check(!prior || prior.subject === subject(identity), 'identity');
    const retained = prior?.credential.scopes ?? [];
    const selected = empty ? [] : retained;
    const choices = this.authority.choices(identity);
    const html = this.authority.options.renderChoices?.(identity, choices, {
      selected, prior: retained, language: this.language, clientName: this.#clientName,
    });
    const content = html === undefined ? picker(this.#describe(choices), selected, this.text)
      : `<div class="picker">${html}</div>`;
    const { auth } = intent;
    const text = this.text;
    const warning = this.#clientName === checkName
      ? `<p class="warning">${text.checkWarning}</p>` : `<p>${text.own}</p>`;
    const details = `<details><summary>${text.details}</summary><dl>
      <dt>${text.client}</dt><dd><bdi>${escape(auth.clientId)}</bdi></dd>
      <dt>${text.service}</dt><dd>${escape(this.authority.options.audience)}</dd>
      <dt>${text.address}</dt><dd>${escape(auth.redirect)}</dd>
      <dt>${text.scope}</dt><dd>mcp</dd>
      <dt>${text.identityScopes}</dt><dd>openid, profile, offline_access</dd>
    </dl></details>`;
    const notice = prior ? `<aside class="warning">${text.reduction}</aside>` : '';
    const alert = empty ? `<p role="alert" class="warning">${text.noneHelp}</p>` : '';
    return this.#form({ stage: 'choices', intent, identity, expires }, text.choose,
      warning + notice + alert + content + `<p>${text.offline}</p>` + details, choices.length ? text.connect : undefined);
  }

  async post() {
    requireValid(this.request.headers.get('Origin') === this.authority.issuer && !this.url.search);
    const params = parameters(await form(this.request), ['csrf', 'decision', 'scope'], 'scope');
    const key = required(params, 'csrf');
    const page = this.#take(key, false);
    const { intent, stage, expires } = page;
    const decision = required(params, 'decision');
    requireValid(stage === 'choices' && page.identity);
    requireValid(decision === 'cancel' || decision === 'allow' || (decision === 'disconnect' && intent.prior));
    const selected = decision === 'disconnect' ? [] : params.getAll('scope');
    let response: Response;
    if (decision === 'cancel') {
      response = this.#finish(intent);
    } else if (decision === 'allow' && !selected.length) {
      response = this.#choices(intent, page.identity, expires, true);
    } else {
      const draft = offer({ ...page, selected });
      const previous = intent.prior && this.authority.current(intent.prior).credential.scopes;
      const saved = this.authority.save(draft);
      if (previous && !saved?.prior) intent.recorded = { removed: [...previous], revoked: !saved };
      response = saved ? this.#login({
        stage, expires: saved.expires, intent: { ...intent, prior: saved.prior, retired: saved.retired },
        identity: saved.identity, selected: saved.selected,
      }, saved.selected) : this.#finish(intent);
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
    const { leg, verifier, intent, expires } = page;
    requireValid(leg && leg.state === key && verifier);
    // Expire only the cookie that proved this consumed transaction. Provider
    // declines and token failures use the same final response path as success.
    this.expiredCallbackCookie = cookie(key, '', 0);
    if (params.has('error')) {
      requireValid(!params.has('code'));
      return this.#finish(intent);
    }
    const { identity, credential } = await redeem(this.authority.entra, leg, required(params, 'code'), verifier, params.get('iss'));
    this.authority.signals.check(expires > Date.now(), 'stale');
    this.authority.invited(identity);
    let response: Response;
    if (page.stage === 'identity') {
      response = this.#choices(intent, identity, expires);
    } else {
      this.authority.signals.check(credential && page.identity && subject(page.identity) === subject(identity), 'identity');
      const code = this.authority.issue({ ...offer(page), identity }, credential);
      response = this.#finish(intent, code);
    }
    return response;
  }
}
