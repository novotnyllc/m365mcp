import { boundedText, parseUniqueJSON } from './body.ts';
import { messages } from './messages.ts';
import { Browser } from './browser.ts';
import { browserSecurity, screen, wantsHTML } from './screen.ts';
import { binding, checkDocument, checkPath, Denied, endpoints, form, isResource, metadata, parameters, registration, required, requireValid } from './clients.ts';
import { Authority, type BrokerOptions } from './grants.ts';
import type { Reason } from './signals.ts';
import type { BrokerEnv } from './state.ts';

export type { Identity } from './entra.ts';
export type { BrokerOptions, Grant, Level } from './grants.ts';
export type { BrokerEnv, Policy, Tenant } from './state.ts';

const resourceMetadata = '/.well-known/oauth-protected-resource';
const forwarded = new Set(['content-type', 'accept', 'origin', 'mcp-protocol-version', 'mcp-method', 'mcp-name']);

// These endpoints and download links use bearers or public client data and never cookies, so browser clients may call them from any origin.
const crossOrigin = new Set([resourceMetadata, ...endpoints, ...endpoints.map(path => resourceMetadata + path), '/.well-known/oauth-authorization-server', checkPath,
  '/register', '/token', '/revoke']);

function allowOrigin(response: Response) {
  response.headers.set('Access-Control-Allow-Origin', '*');
  response.headers.set('Access-Control-Expose-Headers', 'WWW-Authenticate');
  return response;
}

function protect(response: Response, expiredCookie?: string) {
  const result = new Response(response.body, response);
  if (expiredCookie) result.headers.append('Set-Cookie', expiredCookie);
  result.headers.set('Cache-Control', 'private, no-store');
  result.headers.set('Pragma', 'no-cache');
  for (const [key, value] of Object.entries(browserSecurity)) {
    if (key !== 'Content-Security-Policy' || !result.headers.has(key)) result.headers.set(key, value);
  }
  return result;
}

// This unauthenticated return can only display instructions. Microsoft remains the source of consent status.
function adminReturn(request: Request, params: URLSearchParams, { name, subtitle }: BrokerOptions) {
  parameters(params, ['admin_consent', 'state', 'tenant', 'scope']);
  requireValid(request.method === 'GET' && params.get('admin_consent') === 'True' &&
    /^admin\.[a-zA-Z0-9_-]{43}$/.test(required(params, 'state')) &&
    /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(required(params, 'tenant')));
  if (params.has('scope')) {
    // RFC 6749 section 3.3 permits printable ASCII except quotes and backslashes in scope tokens.
    requireValid(required(params, 'scope').split(' ').every(scope => /^[\x21\x23-\x5B\x5D-\x7E]+$/.test(scope)));
  }
  const language = request.headers.get('Accept-Language');
  const { instructions, verify } = messages(language);
  return wantsHTML(request)
    ? screen({ stage: 'admin', name, subtitle, language, title: verify, content: `<p>${instructions}</p>` })
    : new Response(messages().instructions);
}

type Outcome = { reason?: Reason };

function challenge(issuer: string, endpoint: string) {
  return new Response(null, {
    status: 401,
    headers: { 'WWW-Authenticate': `Bearer resource_metadata="${issuer + resourceMetadata + endpoint}", scope="mcp"` },
  });
}

function failure(error: unknown, path: string) {
  const status = error instanceof Denied ? 400 : 503;
  const code = status === 503 ? 'temporarily_unavailable' : path === '/token' ? 'invalid_grant'
    : path === '/register' ? (error as Denied).reason === 'redirect' ? 'invalid_redirect_uri' : 'invalid_client_metadata'
    : (error as Denied).reason === 'client' ? 'unauthorized_client' : 'invalid_request';
  return Response.json({ error: code }, { status });
}

export class Broker {
  readonly #authority: Authority;

  constructor(storage: DurableObjectStorage, env: BrokerEnv, options: BrokerOptions) {
    this.#authority = new Authority(storage, env, options);
  }

  async alarm() {
    const { vault } = this.#authority;
    vault.storage.transactionSync(() => vault.cleanup());
    await vault.schedule();
    await this.#authority.signals.alarm();
  }

  async #token(request: Request, revoking: boolean, browser: Browser, outcome: Outcome) {
    const params = await form(request);
    requireValid(!request.headers.has('Authorization'), 'client_request');
    const clientId = params.get('client_id');
    if (!clientId) {
      outcome.reason = 'client';
      this.#authority.signals.count('client');
      return Response.json({ error: 'invalid_client' }, { status: 400 });
    }
    if (revoking) {
      parameters(params, ['token', 'token_type_hint', 'client_id', 'resource']);
      requireValid(!params.has('resource') || isResource(params.get('resource'), this.#authority.issuer));
      this.#authority.revoke(clientId, required(params, 'token'));
      return new Response(null);
    }
    binding(params, this.#authority.issuer);
    let minted;
    switch (required(params, 'grant_type')) {
      case 'authorization_code':
        minted = this.#authority.exchange(clientId, required(params, 'code'),
          required(params, 'redirect_uri'), required(params, 'code_verifier'));
        break;
      case 'refresh_token':
        minted = await this.#authority.refresh(clientId, required(params, 'refresh_token'));
        break;
      default:
        outcome.reason = 'client_request';
        this.#authority.signals.count('client_request');
        return Response.json({ error: 'unsupported_grant_type' }, { status: 400 });
    }
    const { recheck, ...tokens } = minted;
    browser.release = recheck;
    return Response.json(tokens);
  }

  async #register(request: Request) {
    requireValid(request.method === 'POST' && /^application\/json(?:\s*;|$)/i.test(request.headers.get('Content-Type') ?? ''), 'client_request');
    const document = await boundedText(request, 4096).then(parseUniqueJSON).catch(() => { throw new Denied('client_request'); });
    const client = registration(document);
    return Response.json({
      client_id: this.#authority.vault.register(client), client_id_issued_at: Math.floor(Date.now() / 1000),
      client_name: (document as { client_name?: unknown }).client_name,
      redirect_uris: client.redirects, token_endpoint_auth_method: 'none',
      grant_types: ['authorization_code', 'refresh_token'], response_types: ['code'], scope: 'mcp',
    }, { status: 201 });
  }

  async #mcp(request: Request, browser: Browser, outcome: Outcome, endpoint: string) {
    const { issuer, options } = this.#authority;
    const credential = /^Bearer ([\w-]{43})$/i.exec(request.headers.get('Authorization') ?? '')?.[1];
    try {
      requireValid(credential, 'no_bearer');
      const grant = this.#authority.authenticate(credential);
      browser.release = grant.recheck;
      const headers = new Headers();
      for (const [name, value] of request.headers) {
        requireValid(!name.startsWith('mcp-') || forwarded.has(name));
        if (forwarded.has(name)) headers.set(name, value);
      }
      return await options.handle(new Request(request, { headers }), grant, reason => {
        outcome.reason = reason;
        this.#authority.signals.count(reason);
      });
    } catch (error) {
      if (error instanceof Denied) outcome.reason = error.reason;
      if (!browser.release && error instanceof Denied) return challenge(issuer, endpoint);
      // Handler failures still pass through alarm scheduling and the final grant check.
      return failure(error, '/mcp');
    }
  }

  async #download(request: Request, value: string) {
    if (request.method !== 'GET') return new Response(null, { status: 405, headers: { Allow: 'GET' } });
    const { options } = this.#authority;
    try {
      requireValid(options.download);
      const { target, grant } = this.#authority.open(value);
      // The sender of a file controls its type and name, so neither is repeated here.
      return new Response(await options.download(target, grant, request.signal), { headers: {
        'Content-Type': 'application/octet-stream', 'Content-Disposition': 'attachment; filename="download"',
      } });
    } catch (error) {
      // The link is used up either way, so do not invite a retry.
      return error instanceof Denied ? Response.json({ error: 'link_unavailable' }, { status: 404 })
        : Response.json({ error: 'download_failed' }, { status: 502 });
    }
  }

  async fetch(request: Request) {
    const { pathname: path, searchParams } = new URL(request.url);
    const open = crossOrigin.has(path) || path.startsWith('/download/');
    if (!open || request.method !== 'OPTIONS') {
      const outcome: Outcome = {};
      const response = await this.#route(request, outcome);
      // Administrator returns are static instructions and never touch storage.
      if (path !== '/oauth/callback' || !searchParams.has('admin_consent')) this.#authority.signals.attempt(endpoints.includes(path) ? '/mcp' : path, response.status, outcome.reason);
      return open ? allowOrigin(response) : response;
    }
    return allowOrigin(protect(new Response(null, { status: 204, headers: {
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS', 'Access-Control-Allow-Headers': 'Authorization, *',
    } })));
  }

  async #route(request: Request, outcome: Outcome) {
    const { issuer, vault, options, signals } = this.#authority;
    const url = new URL(request.url);
    const endpoint = endpoints.find(path => [path, resourceMetadata + path].includes(url.pathname)) ?? '/mcp';
    const path = url.pathname === endpoint ? '/mcp' : url.pathname === resourceMetadata + endpoint ? resourceMetadata : url.pathname;
    let browser: Browser | undefined;
    try {
      requireValid(url.origin === issuer && !url.username && !url.password && !url.hash && request.url.length <= 16384, 'client_request');
      requireValid(!url.search || ['/authorize', '/oauth/callback'].includes(path), 'client_request');
      browser = new Browser(this.#authority, request, url);
      let response: Response;
      switch (path) {
        case checkPath:
          requireValid(request.method === 'GET' && request.url === issuer + checkPath);
          return protect(Response.json(checkDocument(issuer)));
        case resourceMetadata:
          requireValid(request.method === 'GET');
          return protect(Response.json({
            resource: issuer + endpoint, authorization_servers: [issuer],
            bearer_methods_supported: ['header'], scopes_supported: ['mcp'],
          }));
        case '/.well-known/oauth-authorization-server':
          requireValid(request.method === 'GET');
          return protect(Response.json(metadata(issuer)));
        case '/authorize':
          response = await browser.start();
          break;
        case '/oauth/consent':
          response = await browser.post();
          break;
        case '/oauth/callback':
          if (url.searchParams.has('admin_consent')) return protect(adminReturn(request, url.searchParams, options));
          response = await browser.callback();
          break;
        case '/register':
          response = await this.#register(request);
          break;
        case '/token':
        case '/revoke':
          response = await this.#token(request, path === '/revoke', browser, outcome);
          break;
        case '/mcp':
          response = await this.#mcp(request, browser, outcome, endpoint);
          break;
        default: {
          const link = /^\/download\/([\w-]{43})$/.exec(path)?.[1];
          return protect(link ? await this.#download(request, link) : new Response(null, { status: 404 }));
        }
      }
      await signals.flush();
      await vault.schedule();
      try {
        browser.release?.();
      } catch (error) {
        if (!(error instanceof Denied) || path !== '/mcp') throw error;
        outcome.reason = error.reason;
        await signals.flush();
        return protect(challenge(issuer, endpoint));
      }
      return protect(response, browser.expiredCallbackCookie);
    } catch (error) {
      if (error instanceof Denied) {
        outcome.reason = error.reason;
        if (error.reason && !error.counted && path !== '/oauth/callback') signals.count(error.reason);
      }
      if (path === '/oauth/callback' && !url.searchParams.has('admin_consent') &&
        !browser?.expiredCallbackCookie && error instanceof Denied && !error.counted) signals.count('callback_binding');
      await signals.flush();
      if (['/authorize', '/oauth/consent', '/oauth/callback'].includes(path) && wantsHTML(request)) {
        const denied = error instanceof Denied;
        const language = request.headers.get('Accept-Language');
        const text = messages(language);
        const unsupported = denied && error.reason === 'client';
        return protect(screen({
          stage: 'error', name: options.name, subtitle: options.subtitle, language, status: denied ? 400 : 503,
          title: unsupported ? text.unsupported : denied ? text.invalid : text.outage,
          content: `<p>${unsupported ? text.unsupportedHelp : denied ? text.invalidHelp : text.outageHelp}</p>${unsupported ? '' : `<p>${text.recovery}</p>`}`,
        }), browser?.expiredCallbackCookie);
      }
      return protect(failure(error, path), browser?.expiredCallbackCookie);
    }
  }
}
