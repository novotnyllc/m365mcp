import { boundedText, parseUniqueJSON } from './body.ts';
import { createHash, randomBytes } from 'node:crypto';
import type { Reason } from './signals.ts';

export const checkPath = '/clients/connection-check.json';

export type Client = { label: string; host?: string; redirects: string[] };

export function checkDocument(issuer: string) {
  return {
    client_id: issuer + checkPath, client_name: 'Connection check', application_type: 'native',
    redirect_uris: ['http://127.0.0.1/callback'], token_endpoint_auth_method: 'none',
    grant_types: ['authorization_code', 'refresh_token'], response_types: ['code'], scope: 'mcp',
  };
}

export const loopback = ['127.0.0.1', '[::1]', 'localhost'];
const unsafeSchemes = ['about:', 'blob:', 'data:', 'file:', 'filesystem:', 'ftp:', 'javascript:', 'vbscript:', 'view-source:', 'ws:', 'wss:'];

export function validRedirect(uri: string) {
  const url = URL.parse(uri);
  return !!url && /^[^\s:]+:\/[\x21-\x7E]*$/.test(uri) && !/[#\\]/.test(uri) && !url.username && !url.password && url.port !== '0' &&
    // Without an authority, a browser would resolve a web address against this issuer.
    (!/^https?:$/.test(url.protocol) || /^https?:\/\/[^/?]/i.test(uri)) &&
    !unsafeSchemes.includes(url.protocol) && (url.protocol !== 'http:' || loopback.includes(url.hostname)) &&
    !['code', 'state', 'iss', 'error'].some(key => url.searchParams.has(key));
}

// A native app picks its loopback port at run time. Everything else must match exactly as written.
const withoutPort = (uri: string) =>
  uri.replace(/^(http:\/\/(?:127\.0\.0\.1|\[::1\]|localhost)):\d+(?=[/?]|$)/i, '$1');
function matches(redirects: string[], uri: string) {
  return validRedirect(uri) && redirects.some(item => withoutPort(item) === withoutPort(uri));
}

function describe(document: unknown, host?: string): Client {
  requireValid(document && typeof document === 'object', 'client');
  const { client_name: raw, redirect_uris: redirects } = document as { client_name?: unknown; redirect_uris?: unknown };
  requireValid(Array.isArray(redirects) && redirects.length && redirects.length <= 32 &&
    redirects.every((uri): uri is string => typeof uri === 'string'), 'redirect');
  const label = typeof raw === 'string' ? raw.replace(/[()\p{C}\p{Zl}\p{Zp}]/gu, '').trim().slice(0, 64) : '';
  return { label, host, redirects };
}

export function registration(document: unknown) {
  const client = describe(document);
  requireValid(client.redirects.every(validRedirect), 'redirect');
  return client;
}

// The source of each metadata read in flight.
const lookups: string[] = [];
// Read a Client ID Metadata Document. The URL is the client's identity, so the document must name itself.
export async function published(id: string, issuer: string, source = ''): Promise<Client> {
  if (id === issuer + checkPath) return describe(checkDocument(issuer));
  const url = URL.parse(id);
  requireValid(url && url.protocol === 'https:' && url.href === id && id.length <= 2048 && !url.port && !url.username &&
    !url.password && !id.includes('#') && url.pathname !== '/' && url.origin !== issuer &&
    /\.[a-z][a-z0-9-]*$/.test(url.hostname), 'client');
  // shortcut: 8 sources together can still fill the total, add an edge rate limit on /authorize when that happens
  requireValid(lookups.length < 16 && (!source || lookups.filter(other => other === source).length < 2), 'admission');
  lookups.push(source);
  try {
    const response = await fetch(id, {
      headers: { Accept: 'application/json' }, redirect: 'error', signal: AbortSignal.timeout(5000),
    });
    requireValid(response.status === 200 &&
      /^application\/(?:[\w.-]+\+)?json(?:\s*;|$)/i.test(response.headers.get('Content-Type') ?? ''));
    const document = parseUniqueJSON(await boundedText(response, 16384));
    requireValid(document && typeof document === 'object' && (document as { client_id?: unknown }).client_id === id);
    return describe(document, url.host);
  } catch {
    throw new Denied('client');
  } finally {
    lookups.splice(lookups.indexOf(source), 1);
  }
}

export const opaque = () => randomBytes(32).toString('base64url');
export const digest = (value: string) => createHash('sha256').update(value).digest('base64url');

export class Denied extends Error {
  readonly reason?: Reason;
  readonly counted: boolean;
  constructor(reason?: Reason, counted = false) {
    super();
    this.reason = reason;
    this.counted = counted;
  }
}
export function requireValid(condition: unknown, reason?: Reason): asserts condition {
  if (!condition) throw new Denied(reason);
}

export function parameters(params: URLSearchParams, fields: string[], repeated?: string) {
  for (const name of params.keys()) {
    requireValid(fields.includes(name) && (name === repeated || params.getAll(name).length === 1), 'client_request');
  }
  return params;
}

export function required(params: URLSearchParams, key: string) {
  const value = params.get(key);
  requireValid(value && !/[\p{Cc}]/u.test(value), 'client_request');
  return value;
}

export async function form(request: Request) {
  requireValid(request.method === 'POST' && request.body &&
    /^application\/x-www-form-urlencoded(?:\s*;\s*charset=utf-8)?$/i.test(request.headers.get('Content-Type') ?? ''), 'client_request');
  try {
    return new URLSearchParams(await boundedText(request, 65536));
  } catch {
    throw new Denied('client_request');
  }
}

// The label is self-declared. The host is where its metadata was read, when it was published.
export type Authorization = Pick<Client, 'label' | 'host'> & { clientId: string; redirect: string; state?: string; challenge: string };

// One server at several addresses. Some clients save a server's name and tools for each address, so a new one refreshes them.
// The last is for a second account in one client.
export const endpoints = ['/mcp', '/mcp/v2', '/mcp/org'];
export const isResource = (value: string | null, issuer: string) => endpoints.some(path => value === issuer + path);

// RFC 6749 requires unknown parameters to be ignored and repeated ones to be refused.
export function binding(params: URLSearchParams, issuer: string) {
  requireValid(new Set(params.keys()).size === params.size &&
    (!params.has('resource') || isResource(params.get('resource'), issuer)) &&
    (!params.has('scope') || params.get('scope') === 'mcp'), 'client_request');
  return required(params, 'client_id');
}

export async function authorization(params: URLSearchParams, issuer: string,
  resolve: (id: string) => Promise<Client>): Promise<Authorization> {
  const clientId = binding(params, issuer);
  const redirect = required(params, 'redirect_uri');
  const challenge = required(params, 'code_challenge');
  const state = params.has('state') ? required(params, 'state') : undefined;
  requireValid(params.get('response_type') === 'code' &&
    params.get('code_challenge_method') === 'S256' && /^[A-Za-z0-9_-]{43}$/.test(challenge), 'client_request');
  const client = await resolve(clientId);
  requireValid(matches(client.redirects, redirect), 'redirect');
  return { clientId, label: client.label, host: client.host, redirect, challenge, state };
}

export function metadata(issuer: string) {
  return {
    issuer,
    authorization_endpoint: issuer + '/authorize',
    token_endpoint: issuer + '/token',
    registration_endpoint: issuer + '/register',
    revocation_endpoint: issuer + '/revoke',
    revocation_endpoint_auth_methods_supported: ['none'],
    client_id_metadata_document_supported: true,
    authorization_response_iss_parameter_supported: true,
    response_types_supported: ['code'],
    grant_types_supported: ['authorization_code', 'refresh_token'],
    code_challenge_methods_supported: ['S256'],
    token_endpoint_auth_methods_supported: ['none'],
    scopes_supported: ['mcp'],
  };
}
