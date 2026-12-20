import { boundedText } from './body.ts';
import { createHash, randomBytes } from 'node:crypto';

export const client = 'https://chatgpt.com/oauth/codex/client.json';
export const clientName = 'Codex';
export const checkPath = '/clients/connection-check.json';
export const checkName = 'Connection check';
export type ClientName = typeof clientName | typeof checkName;

// Two exact pins. Neither a URL supplied by a client nor its metadata is fetched.
export function pinnedName(id: string | null, issuer: string): ClientName | undefined {
  if (id === client) return clientName;
  if (id === issuer + checkPath) return checkName;
}

export function checkDocument(issuer: string) {
  return {
    client_id: issuer + checkPath, client_name: checkName, application_type: 'native',
    redirect_uris: ['http://127.0.0.1/callback'], token_endpoint_auth_method: 'none',
    grant_types: ['authorization_code', 'refresh_token'], response_types: ['code'], scope: 'mcp',
  };
}

export const opaque = () => randomBytes(32).toString('base64url');
export const digest = (value: string) => createHash('sha256').update(value).digest('base64url');

export class Denied extends Error {}
export function requireValid(condition: unknown): asserts condition {
  if (!condition) throw new Denied();
}

export function parameters(params: URLSearchParams, fields: string[], repeated?: string) {
  for (const name of params.keys()) {
    requireValid(fields.includes(name) && (name === repeated || params.getAll(name).length === 1));
  }
  return params;
}

export function required(params: URLSearchParams, key: string) {
  const value = params.get(key);
  requireValid(value && !/[\p{Cc}]/u.test(value));
  return value;
}

export async function form(request: Request) {
  requireValid(request.method === 'POST' && request.body &&
    /^application\/x-www-form-urlencoded(?:\s*;\s*charset=utf-8)?$/i.test(request.headers.get('Content-Type') ?? ''));
  try {
    return new URLSearchParams(await boundedText(request, 65536));
  } catch {
    throw new Denied();
  }
}

export type Authorization = { clientId: string; redirect: string; state: string; challenge: string };

export function binding(params: URLSearchParams, issuer: string) {
  const id = required(params, 'client_id');
  requireValid(pinnedName(id, issuer) && params.get('resource') === issuer + '/mcp' &&
    (!params.has('scope') || params.get('scope') === 'mcp'));
  return id;
}

export function authorization(params: URLSearchParams, issuer: string): Authorization {
  parameters(params, ['client_id', 'redirect_uri', 'resource', 'scope', 'response_type', 'state',
    'code_challenge', 'code_challenge_method']);
  const clientId = binding(params, issuer);
  const redirect = required(params, 'redirect_uri');
  const port = /^http:\/\/(?:localhost|127\.0\.0\.1):([1-9]\d{0,4})\/callback$/.exec(redirect)?.[1];
  const challenge = required(params, 'code_challenge');
  requireValid(clientId === client || redirect.startsWith('http://127.0.0.1:'));
  requireValid(port && Number(port) <= 65535 && params.get('response_type') === 'code' &&
    params.get('code_challenge_method') === 'S256' && /^[A-Za-z0-9_-]{43}$/.test(challenge));
  return { clientId, redirect, challenge, state: required(params, 'state') };
}

export function metadata(issuer: string) {
  return {
    issuer,
    authorization_endpoint: issuer + '/authorize',
    token_endpoint: issuer + '/token',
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
