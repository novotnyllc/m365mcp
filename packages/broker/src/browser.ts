import { list, reviewSections } from './review.ts';
import { messages, type Messages } from './messages.ts';
import { boundedText } from './body.ts';
import { escape, screen, wantsHTML } from './screen.ts';
import { authorization, checkName, pinnedName, type ClientName, digest, form, opaque, parameters, required,
  requireValid, type Authorization } from './clients.ts';
import { authorizeUrl, redeem, type Identity, type Leg } from './entra.ts';
import { Authority, browserLifetime, reachable, type Offer, type Right, type Stamp, type Ticket } from './grants.ts';
import { subject } from './state.ts';

type Connect = {
  kind: 'connect';
  auth: Authorization;
  prior?: Stamp;
  retired?: Stamp;
  recorded?: { removed: string[]; revoked: boolean };
};
type Approval = { kind: 'approval'; ticket: Ticket; id: string };
type Intent = Connect | Approval;
type Stage = 'start' | 'identity' | 'choices' | 'review' | 'delegated' | 'confirm';
type Page = {
  stage: Stage;
  intent: Intent;
  expires: number;
  identity?: Identity;
  selected?: string[];
  leg?: Leg;
  verifier?: string;
};
type Pending = Page & { cookieHash: string; policy: string };

function picker(choices: readonly Right[], pending: readonly Right[], selected: readonly string[], text: Messages) {
  const options = choices.map(r => `<li><label class="option">
    <input type="checkbox" name="right" value="${escape(r.id)}"${selected.includes(r.id) ? ' checked' : ''}>
    <span><strong>${escape(r.label)}</strong><span>${escape(r.description)}</span>
    ${r.scopes.length ? `<code>${escape(r.scopes.join(', '))}</code>` : ''}</span></label></li>`);
  const available = options.length
    ? `<p>${text.choiceHelp}</p><ul class="options">${options.join('')}</ul>`
    : `<p>${text.empty}</p>`;
  return available + (pending.length ? `<h2>${text.pending}</h2>` + list(pending) : '');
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
  requireValid(intent.kind === 'connect' && identity && selected);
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

  #bound(intent: Intent) {
    if (intent.kind === 'approval') return intent.ticket.stamp;
    return intent.prior;
  }

  #save(page: Page, key: string, response: Response) {
    const { vault, version } = this.authority;
    const stamp = this.#bound(page.intent);
    const prior = stamp && this.authority.current(stamp);
    const retired = page.intent.kind === 'connect' ? page.intent.retired : undefined;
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
    const stamp = this.#bound(page.intent);
    const clientId = page.intent.kind === 'connect' ? page.intent.auth.clientId : page.intent.ticket.stamp.clientId;
    this.#identify(clientId);
    if (stamp) requireValid(this.authority.current(stamp).clientId === clientId);
    if (page.intent.kind === 'connect' && page.intent.retired) this.authority.review(offer(page));
    return page;
  }

  #form(page: Page, title: string, content: string, label?: string, consequence?: string) {
    const { stage, intent } = page;
    requireValid(stage !== 'identity' && stage !== 'delegated');
    const { name, subtitle, choiceAssets } = this.authority.options;
    const csrf = opaque();
    const bound = this.#bound(intent);
    const profile = page.identity && bound && this.authority.current(bound).identity;
    const identity = page.identity && {
      ...page.identity,
      name: page.identity.name || profile?.name || '',
      email: page.identity.email || profile?.email,
      nickname: this.authority.invited(page.identity).label?.trim() || profile?.nickname,
    };
    return this.#save(page, csrf, screen({
      stage, title, name, subtitle, content, identity, clientName: this.#clientName, approval: intent.kind === 'approval',
      form: {
        csrf, label, consequence, destructive: stage === 'review' && !page.selected?.length && !!bound,
        redirect: intent.kind === 'connect' ? intent.auth.redirect : undefined,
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
    const page: Page = { stage: 'start', intent: { kind: 'connect', auth, prior }, expires: Date.now() + browserLifetime };
    const text = this.text;
    const start = this.authority.options.startSummary ?? text.account;
    const summary = typeof start === 'string' ? start : start(this.language);
    const warning = this.#clientName === checkName
      ? `<p class="warning">${text.checkWarning}</p>` : `<p>${text.own}</p>`;
    return this.#form(page, prior ? text.update : text.start,
      `<p>${escape(summary)} ${text.next}</p>${warning}<p>${prior ? text.same : text.separate}</p>
      <details><summary>${text.details}</summary><dl>
        <dt>${text.client}</dt><dd><bdi>${escape(auth.clientId)}</bdi></dd>
        <dt>${text.service}</dt><dd>${escape(issuer)}/mcp</dd>
        <dt>${text.address}</dt><dd>${escape(auth.redirect)}</dd>
        <dt>${text.scope}</dt><dd>mcp</dd>
        <dt>${text.identityScopes}</dt><dd>openid, profile</dd>
      </dl></details>
      ${prior ? '' : `<details><summary>${text.replace}</summary><p>${text.replaceHelp}</p></details>`}`);
  }

  approve() {
    requireValid(this.request.method === 'GET' && this.authority.options.approval);
    const id = digest(required(parameters(this.url.searchParams, ['ticket']), 'ticket'));
    const ticket = this.authority.vault.read<Ticket>('ticket', id);
    requireValid(ticket);
    this.#identify(this.authority.current(ticket.stamp).clientId);
    return this.#form({ stage: 'start', intent: { kind: 'approval', ticket, id }, expires: ticket.expires },
      this.text.reviewChange, `<p>${this.text.requested}</p>
      <details><summary>${this.text.signDetails}</summary><dl><dt>${this.text.client}</dt><dd>${escape(ticket.stamp.clientId)}</dd>
      <dt>${this.text.identityScopes}</dt><dd>openid, profile</dd></dl></details>`);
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

  #describe(rights: readonly Right[]) {
    const { describeChoice } = this.authority.options;
    return rights.map(right => {
      if (!describeChoice) return right;
      const { label, description } = describeChoice(right, this.language);
      return { ...right, label, description };
    });
  }

  #finish(intent: Intent, code?: string) {
    const text = this.text;
    const { name, subtitle } = this.authority.options;
    const language = this.language;
    if (intent.kind === 'approval') {
      return wantsHTML(this.request) ? screen({
        stage: 'outcome', clientName: this.#clientName, name, subtitle, language, title: text.canceled, content: `<p>${text.canceledHelp}</p>`,
      }) : new Response('Canceled. No change approved.');
    }
    if (intent.retired && !code) this.authority.cancelReplacement(intent.retired);
    const params = new URLSearchParams({ state: intent.auth.state, iss: this.authority.issuer });
    if (code) params.set('code', code);
    else params.set('error', 'access_denied');
    const destination = intent.auth.redirect + '?' + params;
    // Only a confirmed reduction may produce a receipt. Keep successful codes on the redirect path.
    if (!code && intent.recorded && wantsHTML(this.request)) {
      const { removed, revoked } = intent.recorded;
      const rights = this.authority.options.rights.filter(right => removed.includes(right.id));
      return screen({
        stage: 'outcome', clientName: this.#clientName, name, subtitle, language, title: revoked || intent.retired ? text.revoked : text.reduced,
        content: `${revoked || intent.retired ? `<p>${text.ended}</p>` : ''}
          ${revoked ? '' : `<p>${text.noAdditions}</p>`}
          <p>${text.finish}</p>
          <a class="return" href="${escape(destination)}" rel="noreferrer noopener" referrerpolicy="no-referrer">${text.return}</a>
          <h2>${text.removed}</h2>${list(this.#describe(rights))}`,
      });
    }
    return redirect(destination);
  }

  #choices(intent: Connect, identity: Identity, expires: number, draft?: string[], incomplete = false) {
    const prior = intent.prior && this.authority.current(intent.prior);
    this.authority.signals.check(!prior || prior.subject === subject(identity), 'identity');
    const retained = prior?.frozen.map(([id]) => id) ?? [];
    const selected = draft ?? retained;
    const eligible = this.authority.eligible(identity, selected);
    const choices = eligible.filter(right => right.status !== 'admin-pending');
    const pending = eligible.filter(right => right.status === 'admin-pending');
    const html = this.authority.options.renderChoices?.(identity, choices, {
      selected, prior: retained, pending, language: this.language, clientName: this.#clientName,
    });
    const content = html === undefined ? picker(this.#describe(choices), this.#describe(pending), selected, this.text)
      : `<div class="picker">${html}</div>`;
    const warning = incomplete ? `<aside class="warning" role="alert">${this.text.incomplete}</aside>` : '';
    return this.#form({ stage: 'choices', intent, identity, expires }, this.text.choose, warning + content,
      choices.length || prior ? this.text.review : undefined);
  }

  #review(page: Page) {
    const { identity, intent, selected } = page;
    requireValid(intent.kind === 'connect' && identity && selected);
    const rights = this.authority.draft(identity, selected);
    if (!rights) return this.#choices(intent, identity, page.expires, selected, true);
    const previous = intent.prior && this.authority.current(intent.prior);
    const prior = previous ? this.authority.selection(identity, previous.frozen.map(([id]) => id)) : [];
    const retained = new Set(reachable(prior.filter(right => selected.includes(right.id)), 'selected').map(right => right.id));
    const { options } = this.authority;
    const text = this.text;
    const { html: changes, permissionsHeading, removing, keeping } = reviewSections(options, this.language, text,
      this.#describe(rights), this.#describe(prior), retained, Boolean(previous));
    const scopes = [...this.authority.scopes(rights), 'openid', 'profile', 'offline_access'];
    const permissions = rights.length
      ? `${permissionsHeading}<p>${text.effective}</p>
        <dl class="details"><dt>${text.scopes}</dt><dd><code>${escape(scopes.join(', '))}</code></dd>
        <dt>${text.service}</dt><dd>${escape(options.audience)}</dd></dl>
        <p>${text.offline}${this.#clientName === checkName ? ` <strong>${text.checkLimit}</strong>` : ''}</p>`
      : previous ? `<aside class="warning">${text.revokeHelp}</aside>` : `<p>${text.noneHelp}</p>`;
    const review = options.review?.(rights, prior, this.language, this.#clientName);
    const disclosure = review?.disclosure ? `<div class="disclosure">${escape(review.disclosure)}</div>` : '';
    const notices = review?.changes?.map(change => `<aside class="warning">${escape(change)}</aside>`).join('') ?? '';
    const warning = removing && rights.length
      ? `<aside class="warning">${keeping ? '' : `<strong>${text.stops}</strong> `}${text.reduction}</aside>` : '';
    const access = rights.length ? changes + permissions : permissions + changes;
    const label = removing ? text.reduce : text.confirm;
    return this.#form({ stage: 'review', intent, identity, selected, expires: page.expires },
      rights.length ? text.title : previous ? text.revoke : text.none,
      access + disclosure + notices + warning, rights.length ? label : previous ? text.revokeAction : undefined);
  }

  async #outcome(response: Response) {
    if (!wantsHTML(this.request) || !response.ok || !response.body ||
      !/^text\/plain(?:;|$)/i.test(response.headers.get('Content-Type') ?? '')) return response;
    const message = await boundedText(response, 8192);
    const accepted = message.trim() === 'Accepted.' && this.authority.options.approval?.acceptedSummary;
    const summary = typeof accepted === 'function' ? accepted(this.language) : accepted;
    const states = ['Accepted', 'Completed', 'Rejected', 'Unknown', 'Not sent'] as const;
    const state = states.find(status => message.startsWith(status + '.'));
    const result = state ? this.text[state] + message.slice(state.length) : message;
    const warning = state === 'Unknown' || state === 'Rejected' || state === 'Not sent';
    return screen({
      stage: 'outcome', clientName: this.#clientName, name: this.authority.options.name, subtitle: this.authority.options.subtitle,
      language: this.language, title: this.text.status, status: response.status,
      content: `<p${warning ? ' class="warning"' : ''}>${escape(result)}</p>
        ${summary ? `<p>${escape(summary)}</p>` : ''}
        <p>${state === 'Unknown' ? this.text.checkReceipt : this.text.close}</p>`,
    });
  }

  async post() {
    requireValid(this.request.headers.get('Origin') === this.authority.issuer && !this.url.search);
    const params = parameters(await form(this.request), ['csrf', 'decision', 'right', 'acknowledgment'], 'right');
    const key = required(params, 'csrf');
    const page = this.#take(key, false);
    const { intent, stage, expires } = page;
    const decision = required(params, 'decision');
    requireValid(decision === 'cancel' || decision === 'allow' || decision === 'edit');
    const acknowledgment = params.get('acknowledgment');
    requireValid(acknowledgment === null || (stage === 'confirm' && acknowledgment.length <= 512));
    let response: Response;
    if (decision === 'edit') {
      requireValid(stage === 'review' && intent.kind === 'connect' && !params.has('right'));
      const draft = offer(page);
      this.authority.review(draft);
      response = this.#choices(intent, draft.identity, expires, draft.selected);
    } else if (stage === 'confirm') {
      const { approval } = this.authority.options;
      requireValid(intent.kind === 'approval' && approval && page.identity && !params.has('right'));
      const grant = this.authority.approval(intent.ticket);
      this.authority.signals.check(subject(page.identity) === subject(grant.identity), 'identity');
      this.release = grant.recheck;
      if (decision === 'cancel') {
        this.authority.vault.storage.transactionSync(() => {
          grant.recheck();
          requireValid(approval.cancel?.(intent.ticket.ref, grant) === undefined);
        });
        response = this.#finish(intent);
      } else {
        response = await this.#outcome(await approval.confirm(intent.ticket.ref, grant, acknowledgment ?? undefined,
          wantsHTML(this.request) ? this.language : null));
      }
    } else if (decision === 'cancel') {
      response = this.#finish(intent);
    } else if (stage === 'start') {
      if (intent.kind === 'approval') {
        this.authority.vault.consume<Ticket>('ticket', intent.id, ticket => {
          this.authority.current(ticket.stamp);
          requireValid(ticket.stamp.lineage === intent.ticket.stamp.lineage &&
            ticket.ref === intent.ticket.ref && ticket.expires === intent.ticket.expires);
        });
      }
      response = this.#login({ stage, intent, expires });
    } else if (stage === 'choices') {
      response = this.#review({ ...page, selected: params.getAll('right') });
    } else {
      requireValid(stage === 'review' && intent.kind === 'connect');
      const draft = offer(page);
      const previous = intent.prior && this.authority.current(intent.prior).frozen;
      const saved = this.authority.save(draft);
      if (previous) {
        const retained = new Set(saved?.prior && this.authority.current(saved.prior).frozen.map(([id]) => id));
        const removed = previous.map(([id]) => id).filter(id => !retained.has(id));
        if (removed.length) intent.recorded = { removed, revoked: !saved };
      }
      response = saved ? this.#login({
        stage, expires: saved.expires, intent: { ...intent, prior: saved.prior, retired: saved.retired },
        identity: saved.identity, selected: saved.selected,
      }, this.authority.scopes(this.authority.review(saved))) : this.#finish(intent);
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
    if (intent.kind === 'approval') {
      const { approval } = this.authority.options;
      requireValid(approval && page.stage === 'identity');
      const grant = this.authority.approval(intent.ticket);
      this.authority.signals.check(subject(grant.identity) === subject(identity), 'identity');
      const preview = await approval.preview(intent.ticket.ref, grant, this.language);
      const { html, submitLabel, consequence } = typeof preview === 'string'
        ? { html: preview, submitLabel: this.text.approve, consequence: undefined } : preview;
      requireValid(submitLabel.trim() && (typeof preview === 'string' || consequence?.trim()));
      this.release = grant.recheck;
      response = this.#form({ stage: 'confirm', intent, identity, expires },
        this.text.confirmChange, `<div class="preview">${html}</div>`, submitLabel, consequence);
    } else if (page.stage === 'identity') {
      response = this.#choices(intent, identity, expires);
    } else {
      this.authority.signals.check(credential && page.identity && subject(page.identity) === subject(identity), 'identity');
      const code = await this.authority.complete({ ...offer(page), identity }, credential);
      response = this.#finish(intent, code);
    }
    return response;
  }
}
