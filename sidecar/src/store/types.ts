export interface Identity {
  tid: string;
  oid: string;
}
export interface RequestBinding {
  requested?: string;
  client_id: string;
  redirect_uri: string;
  challenge: string;
  state?: string;
}
export interface Approval extends Identity, RequestBinding {
  preset: string;
  scopes: string[];
}
export interface Credentials {
  access: string;
  refresh: string;
  expires: number;
}
export interface Metadata extends Identity {
  pk: string;
  id: string;
  type: "grant" | "access" | "refresh" | "code" | "consent" | "action";
  status: "active" | "consumed" | "revoked" | "retired";
  client_id: string;
  preset: string;
  scopes: string[];
  created_at: number;
  last_used_at: number;
  idle_expiry: number;
  absolute_expiry?: number;
  code_replay_proof?: string;
}
export interface Envelope {
  kid: string;
  version: number;
  iv: string;
  salt: string;
  ciphertext: string;
  tag: string;
}
export interface Document extends Metadata {
  box?: Envelope;
  ttl: number;
  _etag?: string;
}
export type Change =
  | { kind: "create"; id: string; doc: Document }
  | { kind: "replace"; id: string; doc: Document; etag: string }
  | { kind: "delete"; id: string };
export interface Store {
  read(pk: string, id: string): Promise<Document | undefined>;
  batch(pk: string, changes: Change[]): Promise<boolean>;
  children(pk: string): Promise<string[]>;
  list(tid: string, oid: string): Promise<Metadata[]>;
}
export const now = () => Math.floor(Date.now() / 1000);
export function active(d: Metadata | undefined): d is Metadata {
  return !!d && d.status === "active" && d.idle_expiry > now() && (d.absolute_expiry ?? Infinity) > now();
}
export class Denied extends Error {}
export class ReplayDenied extends Denied {}
export class InvalidScope extends Error {}
export class Unavailable extends Error {}
