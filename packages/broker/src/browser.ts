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

function escape(value: string) {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
}

function account(identity: Identity) {
  return `<p>Signed in as <strong>${escape(identity.name || identity.oid)}</strong>
    ${escape(identity.email ?? '')} · Tenant ${escape(identity.tid)}</p>`;
}

function list(rights: readonly Right[]) {
  return '<ul>' + rights.map(r => `<li>${escape(r.label)} — ${escape(r.description)}</li>`).join('') + '</ul>';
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

export const browserSecurity = {
  'Content-Security-Policy': "default-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'",
  'X-Frame-Options': 'DENY',
  'Referrer-Policy': 'strict-origin',
  'X-Content-Type-Options': 'nosniff',
};

// One instance per incoming request. The browser carries no account or redirect authority.
export class Browser {
  readonly authority: Authority;
  readonly request: Request;
  readonly url: URL;
  release?: () => void;

  constructor(authority: Authority, request: Request, url: URL) {
    this.authority = authority;
    this.request = request;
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

  #form(page: Page, title: string, body: string, label: string) {
    const key = opaque();
    const html = `<!doctype html><html lang="en"><meta charset="utf-8">
      <meta name="viewport" content="width=device-width,initial-scale=1"><title>${escape(title)}</title>
      <main><h1>${escape(title)}</h1><p>${clientName} · ${escape(this.authority.options.name)}</p>
      <form method="post" action="/oauth/consent">
      <input type="hidden" name="csrf" value="${key}">${body}
      <button name="decision" value="cancel" formnovalidate>Cancel</button>
      <button name="decision" value="allow">${escape(label)}</button></form></main></html>`;
    const destination = page.intent.kind === 'connect' ? ' ' + new URL(page.intent.auth.redirect).origin : '';
    return this.#save(page, key, new Response(html, { headers: {
      'Content-Type': 'text/html; charset=utf-8',
      'Content-Security-Policy': browserSecurity['Content-Security-Policy'] + ' https://login.microsoftonline.com' + destination,
    } }));
  }

  start(priorAccess?: string) {
    const { issuer } = this.authority;
    requireValid(this.request.method === 'GET');
    const auth = authorization(this.url.searchParams, issuer + '/mcp');
    const prior = priorAccess === undefined ? undefined : this.authority.predecessor(priorAccess);
    const page: Page = { stage: 'start', intent: { kind: 'connect', auth, prior }, expires: Date.now() + browserLifetime };
    return this.#form(page, 'Connect to ' + this.authority.options.name,
      `<p>Only continue if you started this request from ${clientName} (${client}).</p>
      <p>Resource ${escape(issuer)}/mcp · Scope mcp · Return to ${escape(auth.redirect)}</p>
      <p>Sign in with Microsoft (openid, profile). You will choose the delegated permissions next.</p>
      ${prior ? '<p>Review the existing connection before replacing it.</p>' :
        '<p>New connections start with all choices off. To replace existing access, revoke it in the client first. If you cancel after revoking, sign in again to restore access. Disconnecting locally alone may leave a grant active.</p>'}`,
      'Continue to Microsoft');
  }

  approve() {
    requireValid(this.request.method === 'GET' && this.authority.options.approval);
    const id = digest(required(parameters(this.url.searchParams, ['ticket']), 'ticket'));
    const ticket = this.authority.vault.read<Ticket>('ticket', id);
    requireValid(ticket);
    this.authority.current(ticket.stamp);
    return this.#form({ stage: 'start', intent: { kind: 'approval', ticket, id }, expires: ticket.expires },
      'Review a requested change', '<p>Sign in with Microsoft (openid, profile) to see the exact request. Signing in does not approve it.</p>',
      'Continue to Microsoft');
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
    if (intent.kind === 'approval') return new Response('Canceled. No change approved.');
    if (intent.retired && !code) this.authority.cancelReplacement(intent.retired);
    const params = new URLSearchParams({ state: intent.auth.state, iss: this.authority.issuer });
    if (code) params.set('code', code);
    else params.set('error', 'access_denied');
    return redirect(intent.auth.redirect + '?' + params);
  }

  #choices(intent: Connect, identity: Identity, expires: number) {
    const prior = intent.prior && this.authority.current(intent.prior);
    requireValid(!prior || prior.subject === subject(identity));
    const selected = prior?.frozen.map(([id]) => id) ?? [];
    const eligible = this.authority.eligible(identity, selected);
    const choices = eligible.filter(right => right.status !== 'admin-pending');
    const pending = eligible.filter(right => right.status === 'admin-pending');
    const html = this.authority.options.renderChoices?.(identity, choices, {
      selected, pending, language: this.request.headers.get('Accept-Language'),
    }) ?? choices.map(r => `<p><label><input type="checkbox" name="right" value="${escape(r.id)}"
      ${selected.includes(r.id) ? 'checked' : ''}>${escape(r.label)} — ${escape(r.description)}</label>
      (${escape(r.scopes.join(', '))})</p>`).join('');
    return this.#form({ stage: 'choices', intent, identity, expires }, 'Choose access',
      account(identity) + html + (!this.authority.options.renderChoices && pending.length ? '<h2>Needs administrator approval in Microsoft</h2>' + list(pending) : ''),
      'Review choices');
  }

  #review(page: Page) {
    const { identity, intent, selected } = page;
    requireValid(intent.kind === 'connect' && identity && selected);
    const rights = this.authority.selection(identity, selected);
    const previous = intent.prior && this.authority.current(intent.prior);
    const removed = previous ? this.authority.selection(identity,
      previous.frozen.map(([id]) => id).filter(id => !selected.includes(id))) : [];
    const scopes = this.authority.scopes(rights);
    return this.#form({ stage: 'review', intent, identity, selected, expires: page.expires }, 'Confirm access',
      account(identity) + (removed.length ? '<h2>Remove immediately</h2>' + list(removed) +
        '<p>These removals remain in effect if you cancel or Microsoft declines the additions.</p>' : '') +
      (rights.length ? '<h2>Selected access</h2>' + list(rights) +
        `<p>Microsoft permissions requested for ${escape(this.authority.options.audience)} — ${escape(scopes.join(', '))}, openid, profile, offline_access.</p>
        <p>Several choices may need the same permission. Microsoft may return broader previously approved permissions. Only your selections are enabled here. Removing access here does not withdraw Microsoft consent.</p>`
        : previous ? '<p>Revoke this connection and all of its credentials.</p>' : '<p>No access will be granted.</p>'),
      rights.length ? 'Confirm and continue' : 'Confirm');
  }

  async post() {
    requireValid(this.request.headers.get('Origin') === this.authority.issuer && !this.url.search);
    const params = parameters(await form(this.request), ['csrf', 'decision', 'right', 'acknowledgment'], 'right');
    const key = required(params, 'csrf');
    const page = this.#take(key, false);
    const { intent, stage, expires } = page;
    const decision = required(params, 'decision');
    requireValid(decision === 'cancel' || decision === 'allow');
    const acknowledgment = params.get('acknowledgment');
    requireValid(acknowledgment === null || (stage === 'confirm' && acknowledgment.length <= 512));
    let response: Response;
    if (stage === 'confirm') {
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
        response = await approval.confirm(intent.ticket.ref, grant, acknowledgment ?? undefined);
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
      const preview = await approval.preview(intent.ticket.ref, grant);
      this.release = grant.recheck;
      response = this.#form({ stage: 'confirm', intent, identity, expires },
        'Approve this exact change?', account(identity) + preview, 'Approve');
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
