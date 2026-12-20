import { messages } from './messages.ts';
import { Browser } from './browser.ts';
import { browserSecurity, screen, wantsHTML } from './screen.ts';
import { binding, checkDocument, checkPath, pinnedName, Denied, form, metadata, parameters, required, requireValid } from './clients.ts';
import { Authority, type BrokerOptions } from './grants.ts';
import type { BrokerEnv } from './state.ts';

export type { Identity } from './entra.ts';
export type { BrokerOptions, Eligible, Grant, Right } from './grants.ts';
export type { BrokerEnv } from './state.ts';

const resourceMetadata = '/.well-known/oauth-protected-resource';
const discovery = resourceMetadata + '/mcp';
const forwarded = new Set(['content-type', 'accept', 'origin', 'mcp-protocol-version', 'mcp-method', 'mcp-name']);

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

function challenge(issuer: string) {
  return new Response(null, {
    status: 401,
    headers: { 'WWW-Authenticate': `Bearer resource_metadata="${issuer + discovery}", scope="mcp"` },
  });
}

function failure(error: unknown, path: string) {
  const status = error instanceof Denied ? 400 : 503;
  const code = status === 503 ? 'temporarily_unavailable' : path === '/token' ? 'invalid_grant' : 'invalid_request';
  return Response.json({ error: code }, { status });
}

export class Broker {
  readonly #authority: Authority;
  readonly #resource: string;

  constructor(storage: DurableObjectStorage, env: BrokerEnv, options: BrokerOptions) {
    this.#authority = new Authority(storage, env, options);
    this.#resource = env.ISSUER + '/mcp';
    options.expire?.(Date.now());
  }

  async alarm() {
    const { vault, options } = this.#authority;
    vault.storage.transactionSync(() => {
      vault.cleanup();
      options.expire?.(Date.now());
    });
    await vault.schedule(options.nextExpiry?.());
    await this.#authority.signals.alarm();
  }

  async #token(request: Request, revoking: boolean, browser: Browser) {
    const params = await form(request);
    requireValid(!request.headers.has('Authorization'));
    const clientId = params.get('client_id');
    if (!clientId || !pinnedName(clientId, this.#authority.issuer)) return Response.json({ error: 'invalid_client' }, { status: 400 });
    if (revoking) {
      parameters(params, ['token', 'token_type_hint', 'client_id', 'resource']);
      requireValid(!params.has('resource') || params.get('resource') === this.#resource);
      this.#authority.revoke(clientId, required(params, 'token'));
      return new Response(null);
    }
    binding(params, this.#authority.issuer);
    const shared = ['grant_type', 'client_id', 'resource', 'scope'];
    let minted;
    switch (required(params, 'grant_type')) {
      case 'authorization_code':
        parameters(params, [...shared, 'code', 'redirect_uri', 'code_verifier']);
        minted = this.#authority.exchange(clientId, required(params, 'code'),
          required(params, 'redirect_uri'), required(params, 'code_verifier'));
        break;
      case 'refresh_token':
        parameters(params, [...shared, 'refresh_token']);
        minted = await this.#authority.refresh(clientId, required(params, 'refresh_token'));
        break;
      default:
        return Response.json({ error: 'unsupported_grant_type' }, { status: 400 });
    }
    const { recheck, ...tokens } = minted;
    browser.release = recheck;
    return Response.json(tokens);
  }

  async #mcp(request: Request, browser: Browser) {
    const { issuer, options } = this.#authority;
    const origin = request.headers.get('Origin');
    if (origin !== null && origin !== issuer) return new Response(null, { status: 403 });
    const credential = /^Bearer ([\w-]{43})$/i.exec(request.headers.get('Authorization') ?? '')?.[1];
    try {
      requireValid(credential);
      const grant = this.#authority.authenticate(credential);
      browser.release = grant.recheck;
      const headers = new Headers();
      for (const [name, value] of request.headers) {
        requireValid(!name.startsWith('mcp-') || forwarded.has(name));
        if (forwarded.has(name)) headers.set(name, value);
      }
      return await options.handle(new Request(request, { headers }), grant);
    } catch (error) {
      if (!browser.release && error instanceof Denied) return challenge(issuer);
      // Handler failures still pass through alarm scheduling and the final grant check.
      return failure(error, '/mcp');
    }
  }

  // Trusted integration only. No URL parameter, cookie or public route can select an existing grant.
  authorizeReplacement(request: Request, priorAccess: string) {
    return this.#serve(request, priorAccess);
  }

  fetch(request: Request) {
    return this.#serve(request);
  }

  async #serve(request: Request, priorAccess?: string) {
    const { issuer, vault, options, signals } = this.#authority;
    const url = new URL(request.url);
    const path = url.pathname;
    let browser: Browser | undefined;
    try {
      requireValid(url.origin === issuer && !url.username && !url.password && !url.hash && request.url.length <= 16384);
      requireValid(priorAccess === undefined || path === '/authorize');
      requireValid(!url.search || ['/authorize', '/oauth/callback', '/approve'].includes(path));
      browser = new Browser(this.#authority, request, url);
      let response: Response;
      switch (path) {
        case checkPath:
          requireValid(request.method === 'GET' && request.url === issuer + checkPath);
          return protect(Response.json(checkDocument(issuer)));
        case resourceMetadata:
        case discovery:
          requireValid(request.method === 'GET');
          return protect(Response.json({
            resource: this.#resource, authorization_servers: [issuer],
            bearer_methods_supported: ['header'], scopes_supported: ['mcp'],
          }));
        case '/.well-known/oauth-authorization-server':
          requireValid(request.method === 'GET');
          return protect(Response.json(metadata(issuer)));
        case '/authorize':
          response = browser.start(priorAccess);
          break;
        case '/approve':
          response = browser.approve();
          break;
        case '/oauth/consent':
          response = await browser.post();
          break;
        case '/oauth/callback':
          if (url.searchParams.has('admin_consent')) return protect(adminReturn(request, url.searchParams, options));
          response = await browser.callback();
          break;
        case '/token':
        case '/revoke':
          response = await this.#token(request, path === '/revoke', browser);
          break;
        case '/mcp':
          response = await this.#mcp(request, browser);
          break;
        default:
          return protect(new Response(null, { status: 404 }));
      }
      await signals.flush();
      await vault.schedule(options.nextExpiry?.());
      try {
        browser.release?.();
      } catch (error) {
        if (!(error instanceof Denied) || path !== '/mcp') throw error;
        await signals.flush();
        return protect(challenge(issuer));
      }
      return protect(response, browser.expiredCallbackCookie);
    } catch (error) {
      if (path === '/oauth/callback' && !url.searchParams.has('admin_consent') &&
        !browser?.expiredCallbackCookie && error instanceof Denied) signals.count('callback_binding');
      await signals.flush();
      if (['/authorize', '/approve', '/oauth/consent', '/oauth/callback'].includes(path) && wantsHTML(request)) {
        const denied = error instanceof Denied;
        const language = request.headers.get('Accept-Language');
        const text = messages(language);
        return protect(screen({
          stage: 'error', name: options.name, subtitle: options.subtitle, language, status: denied ? 400 : 503,
          title: denied ? text.invalid : text.outage,
          content: `<p>${denied ? text.invalidHelp : text.outageHelp}</p><p>${text.recovery}</p><p>${text.removalReminder}</p>
            <p><code>${denied ? 'invalid_request' : 'temporarily_unavailable'}</code></p>`,
        }), browser?.expiredCallbackCookie);
      }
      return protect(failure(error, path), browser?.expiredCallbackCookie);
    }
  }
}
