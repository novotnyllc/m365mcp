import { boundedText } from './body.ts';
import { escape, screen, wantsHTML } from './screen.ts';
import { authorization, client, clientName, digest, form, opaque, parameters, required,
  requireValid, type Authorization } from './clients.ts';
import { authorizeUrl, redeem, type Identity, type Leg } from './entra.ts';
import { Authority, browserLifetime, type Offer, type Right, type Stamp, type Ticket } from './grants.ts';
import { subject } from './state.ts';

type Connect = {
  kind: 'connect';
  auth: Authorization;
  prior?: Stamp;
  retired?: Stamp;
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

function list(rights: readonly Right[]) {
  return '<ul class="permissions">' + rights.map(r => `<li><strong>${escape(r.label)}</strong>
    <span>${escape(r.description)}</span></li>`).join('') + '</ul>';
}

function picker(choices: readonly Right[], pending: readonly Right[], selected: readonly string[]) {
  const options = choices.map(r => `<li><label class="option">
    <input type="checkbox" name="right" value="${escape(r.id)}"${selected.includes(r.id) ? ' checked' : ''}>
    <span><strong>${escape(r.label)}</strong><span>${escape(r.description)}</span>
    ${r.scopes.length ? `<code>${escape(r.scopes.join(', '))}</code>` : ''}</span></label></li>`);
  const available = options.length
    ? `<p>Choose what ${clientName} can do with this account.</p><ul class="options">${options.join('')}</ul>`
    : '<p>No access options are available for this account.</p>';
  return available + (pending.length ? '<h2>Needs administrator approval in Microsoft</h2>' + list(pending) : '');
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
  readonly url: URL;
  release?: () => void;

  constructor(authority: Authority, request: Request, url: URL) {
    this.authority = authority;
    this.request = request;
    this.language = request.headers.get('Accept-Language');
    this.url = url;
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
    vault.admit();
    vault.put('browser', digest(key), {
      lineage: prior?.lineage ?? retired?.lineage ?? digest(key),
      generation: prior?.generation ?? retired?.generation ?? 0,
      subject: prior?.subject ?? (page.identity ? subject(page.identity) : ''),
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
    if (stamp) this.authority.current(stamp);
    if (page.intent.kind === 'connect' && page.intent.retired) this.authority.review(offer(page));
    return page;
  }

  #form(page: Page, title: string, content: string, label?: string, consequence?: string) {
    const { stage, intent } = page;
    requireValid(stage !== 'identity' && stage !== 'delegated');
    const { name, choiceAssets } = this.authority.options;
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
      stage, title, name, content, identity, approval: intent.kind === 'approval',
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
    const auth = authorization(this.url.searchParams, issuer + '/mcp');
    const prior = priorAccess === undefined ? undefined : this.authority.predecessor(priorAccess);
    const page: Page = { stage: 'start', intent: { kind: 'connect', auth, prior }, expires: Date.now() + browserLifetime };
    const start = this.authority.options.startSummary ?? 'Sign in with your work or school account.';
    const summary = typeof start === 'string' ? start : start(this.language);
    return this.#form(page, prior ? 'Update your connection' : 'Sign in to continue',
      `<p>${escape(summary)} You’ll choose what <strong>${clientName}</strong> can access.</p>
      <p>Continue only if you started this request in ${clientName}.</p>
      ${prior ? '<p>Sign in with the same account. You’ll review changes before replacing this connection.</p>' :
        '<p>This creates a separate connection. All access starts off. Existing connections keep their access.</p>'}
      <details><summary>Connection details</summary><dl>
        <dt>Client ID</dt><dd><bdi>${client}</bdi></dd>
        <dt>Service</dt><dd>${escape(issuer)}/mcp</dd>
        <dt>Return address</dt><dd>${escape(auth.redirect)}</dd>
        <dt>Client scope</dt><dd>mcp</dd>
        <dt>Sign-in scopes</dt><dd>openid, profile</dd>
      </dl></details>
      ${prior ? '' : '<details><summary>Replacing an existing connection?</summary><p>Revoke it first. Removing it locally may leave access active. If you cancel after revoking, you’ll need to sign in again.</p></details>'}`);
  }

  approve() {
    requireValid(this.request.method === 'GET' && this.authority.options.approval);
    const id = digest(required(parameters(this.url.searchParams, ['ticket']), 'ticket'));
    const ticket = this.authority.vault.read<Ticket>('ticket', id);
    requireValid(ticket);
    this.authority.current(ticket.stamp);
    return this.#form({ stage: 'start', intent: { kind: 'approval', ticket, id }, expires: ticket.expires },
      'Review a requested change', `<p>Continue only if you requested this change in <strong>${clientName}</strong>. Sign in with the connected account to review it.</p>
      <details><summary>Sign-in details</summary><dl><dt>Client ID</dt><dd>${client}</dd>
      <dt>Sign-in scopes</dt><dd>openid, profile</dd></dl></details>`);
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

  #finish(intent: Intent, code?: string) {
    if (intent.kind === 'approval') {
      return wantsHTML(this.request) ? screen({
        stage: 'outcome', name: this.authority.options.name, title: 'Review canceled',
        content: '<p>You did not approve this change. You can close this window.</p>',
      }) : new Response('Canceled. No change approved.');
    }
    if (intent.retired && !code) this.authority.cancelReplacement(intent.retired);
    const params = new URLSearchParams({ state: intent.auth.state, iss: this.authority.issuer });
    if (code) params.set('code', code);
    else params.set('error', 'access_denied');
    return redirect(intent.auth.redirect + '?' + params);
  }

  #choices(intent: Connect, identity: Identity, expires: number, draft?: string[]) {
    const prior = intent.prior && this.authority.current(intent.prior);
    requireValid(!prior || prior.subject === subject(identity));
    const retained = prior?.frozen.map(([id]) => id) ?? [];
    const selected = draft ?? retained;
    const eligible = this.authority.eligible(identity, selected);
    const choices = eligible.filter(right => right.status !== 'admin-pending');
    const pending = eligible.filter(right => right.status === 'admin-pending');
    const html = this.authority.options.renderChoices?.(identity, choices, {
      selected, prior: retained, pending, language: this.language,
    });
    const content = html === undefined ? picker(choices, pending, selected) : `<div class="picker">${html}</div>`;
    return this.#form({ stage: 'choices', intent, identity, expires }, `Choose access for ${clientName}`, content,
      choices.length || prior ? 'Review choices' : undefined);
  }

  #review(page: Page) {
    const { identity, intent, selected } = page;
    requireValid(intent.kind === 'connect' && identity && selected);
    const rights = this.authority.selection(identity, selected);
    const previous = intent.prior && this.authority.current(intent.prior);
    const removed = previous ? this.authority.selection(identity,
      previous.frozen.map(([id]) => id).filter(id => !selected.includes(id))) : [];
    const retained = new Set(previous?.frozen.map(([id]) => id));
    const kept = rights.filter(right => retained.has(right.id));
    const added = rights.filter(right => !retained.has(right.id));
    const changes = [
      removed.length ? '<h2>Remove immediately</h2>' + list(removed) : '',
      added.length ? (previous ? '<h2>Add when the connection completes</h2>' : '<h2>Selected access</h2>') + list(added) : '',
      kept.length ? '<h2>Keep access</h2>' + list(kept) : '',
    ].join('');
    const scopes = [...this.authority.scopes(rights), 'openid', 'profile', 'offline_access'];
    const permissions = rights.length
      ? `<h2>Microsoft permissions</h2><p>Microsoft may grant broader permissions. ${clientName} can use only the actions you select here.</p>
        <dl class="details"><dt>Scopes</dt><dd><code>${escape(scopes.join(', '))}</code></dd>
        <dt>Service</dt><dd>${escape(this.authority.options.audience)}</dd></dl>
        <p>Offline access lets this connection renew while you’re away. Removing access here leaves Microsoft consent in place.</p>`
      : previous ? `<aside class="warning">${clientName} will lose all access through this connection immediately. Other connections and Microsoft consent stay in place.</aside>`
        : `<p>Edit your choices to select permissions, or cancel to return to ${clientName}.</p>`;
    const warning = removed.length && rights.length
      ? `<aside class="warning">${kept.length ? '' : '<strong>Your current connection will stop working immediately.</strong> '}
        Confirming removes access listed under “Remove immediately” even if you cancel at Microsoft or the connection fails.</aside>` : '';
    const label = removed.length ? 'Remove and continue' : 'Confirm and continue';
    return this.#form({ stage: 'review', intent, identity, selected, expires: page.expires },
      rights.length ? `Review access for ${clientName}` : previous ? 'Revoke this connection?' : 'No access selected',
      changes + permissions + warning, rights.length ? label : previous ? 'Revoke access' : undefined);
  }

  async #outcome(response: Response) {
    if (!wantsHTML(this.request) || !response.ok || !response.body ||
      !/^text\/plain(?:;|$)/i.test(response.headers.get('Content-Type') ?? '')) return response;
    const message = await boundedText(response, 8192);
    const accepted = message.trim() === 'Accepted.' && this.authority.options.approval?.acceptedSummary;
    const summary = typeof accepted === 'function' ? accepted(this.language) : accepted;
    const warning = /^(Unknown|Not sent|Rejected)\b/i.test(message);
    return screen({
      stage: 'outcome', name: this.authority.options.name, title: 'Change status', status: response.status,
      content: `<p${warning ? ' class="warning"' : ''}>${escape(message)}</p>
        ${summary ? `<p>${escape(summary)}</p>` : ''}
        <p>${/^Unknown\b/i.test(message) ? `Check the receipt in ${clientName} before taking any further action.` :
          `You can close this window and return to ${clientName}.`}</p>`,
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
      requireValid(subject(page.identity) === subject(grant.identity));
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
      const saved = this.authority.save(offer(page));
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
    if (params.has('error')) {
      requireValid(!params.has('code'));
      return this.#finish(intent);
    }
    const { identity, credential } = await redeem(this.authority.entra, leg, required(params, 'code'), verifier, params.get('iss'));
    requireValid(expires > Date.now());
    this.authority.invited(identity);
    let response: Response;
    if (intent.kind === 'approval') {
      const { approval } = this.authority.options;
      requireValid(approval && page.stage === 'identity');
      const grant = this.authority.approval(intent.ticket);
      requireValid(subject(grant.identity) === subject(identity));
      const preview = await approval.preview(intent.ticket.ref, grant, this.language);
      const { html, submitLabel, consequence } = typeof preview === 'string'
        ? { html: preview, submitLabel: 'Approve change', consequence: undefined } : preview;
      this.release = grant.recheck;
      response = this.#form({ stage: 'confirm', intent, identity, expires },
        'Approve this exact change?', `<div class="preview">${html}</div>`, submitLabel, consequence);
    } else if (page.stage === 'identity') {
      response = this.#choices(intent, identity, expires);
    } else {
      requireValid(credential && page.identity && subject(page.identity) === subject(identity));
      const code = await this.authority.complete({ ...offer(page), identity }, credential);
      response = this.#finish(intent, code);
    }
    response.headers.append('Set-Cookie', cookie(key, '', 0));
    return response;
  }
}
