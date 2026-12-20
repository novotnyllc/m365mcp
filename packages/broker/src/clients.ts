import { boundedText } from './body.ts';
import { createHash, randomBytes } from 'node:crypto';

export const client = 'https://chatgpt.com/oauth/codex/client.json';
export const clientName = 'Codex';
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

export type Authorization = { redirect: string; state: string; challenge: string };

export function binding(params: URLSearchParams, resource: string) {
  requireValid(params.get('client_id') === client && params.get('resource') === resource &&
    (!params.has('scope') || params.get('scope') === 'mcp'));
}

export function authorization(params: URLSearchParams, resource: string): Authorization {
  parameters(params, ['client_id', 'redirect_uri', 'resource', 'scope', 'response_type', 'state',
    'code_challenge', 'code_challenge_method']);
  binding(params, resource);
  const redirect = required(params, 'redirect_uri');
  const port = /^http:\/\/(?:localhost|127\.0\.0\.1):([1-9]\d{0,4})\/callback$/.exec(redirect)?.[1];
  const challenge = required(params, 'code_challenge');
  requireValid(port && Number(port) <= 65535 && params.get('response_type') === 'code' &&
    params.get('code_challenge_method') === 'S256' && /^[A-Za-z0-9_-]{43}$/.test(challenge));
  return { redirect, challenge, state: required(params, 'state') };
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
