import { vi } from "vitest";
import {
  type Purpose,
  type Binding,
  type Plan,
  allowance,
  timeout,
  planDigest,
  client,
} from "../../sidecar/src/analysis-wire.ts";
import { controller } from "../src/controller.ts";
import { Ledger } from "../src/ledger.ts";
import type { Store, Change } from "../src/store.ts";
import type { Sandbox } from "../src/sandbox.ts";

export const config = {
  origin: "https://controller.internal.test.eastus2.azurecontainerapps.io",
  key: Buffer.alloc(32, 1),
  cleanupKey: Buffer.alloc(32, 2),
  enabled: true,
};
export const env = {
  ANALYSIS_CONTROLLER_URL: config.origin,
  ANALYSIS_SIGNING_KEY: config.key.toString("base64"),
};

export const plan: Plan = {
  from: "2026-01-01",
  days: 7,
  reads: ["list-mail-messages"],
  program: "function analyze(){return {rows:[]}}",
  shape: "daily-v1",
  revision: "v1." + "a".repeat(22),
};

export function reservation(run = 1, grant = 1, tenant = 1): Binding {
  const opaque = (x: number) => x.toString(16).padStart(32, "0");
  return {
    run: opaque(run),
    grant: opaque(grant),
    tenant: opaque(tenant),
    deadline: Date.now() + timeout,
    seconds: allowance,
    digest: planDigest(config.key, plan),
  };
}

export class Memory implements Store {
  rows = new Map<string, Change>();
  seq = 0;
  beforeCommit = (_changes: Change[]) => {};
  async read(id: string) {
    return structuredClone(this.rows.get(id));
  }
  async commit(changes: Change[]) {
    this.beforeCommit(changes);
    if (changes.some(({ id, etag }) => this.rows.get(id)?.etag !== etag)) return false;
    for (const change of changes)
      this.rows.set(change.id, { ...structuredClone(change), etag: String(++this.seq) });
    return true;
  }
  pause() {
    const row = this.rows.get("admission")!;
    row.value = { ...row.value, paused: true };
    row.etag = String(++this.seq);
  }
}

export function frame(text = '{"rows":[]}') {
  const data = Buffer.from(text);
  const header = Buffer.alloc(4);
  header.writeUInt32BE(data.length);
  return Buffer.concat([header, data]);
}

export function fixture(monthly = 1000, db = new Memory(), settings = config, headroomCents = 500) {
  const logs: string[] = [];
  const sandbox = {
    create: vi.fn<Sandbox["create"]>(async () => "guest"),
    run: vi.fn<Sandbox["run"]>(async () => frame()),
    remove: vi.fn<Sandbox["remove"]>(async () => {}),
    inventory: vi.fn<Sandbox["inventory"]>(async () => []),
  };
  const ledger = new Ledger(db, monthly, headroomCents);
  const handler = controller(settings, ledger, sandbox, (line) => logs.push(line));
  const requests: { purpose: Purpose; body: string; signature: string }[] = [];
  const send: typeof fetch = async (url, init) => {
    const purpose = String(url).slice(settings.origin.length + 1) as Purpose;
    const body = String(init?.body);
    const signature = new Headers(init?.headers).get("x-analysis-signature")!;
    requests.push({ purpose, body, signature });
    const reply = await handler(purpose, signature, body, init!.signal!);
    return new Response(reply.body, {
      headers: { "x-analysis-signature": reply.signature, "content-type": "application/json" },
    });
  };
  const post = client(settings.origin, settings.key, send);
  const signal = new AbortController().signal;
  const reserve = (b: Binding) => post("reserve", b, signal);
  const launch = (b: Binding, abort = signal) => {
    const body = { ...b, plan, inputs: { input1: [] } };
    return post("launch", body, abort);
  };
  const cleanup = () => {
    const body = { nonce: "f".repeat(32), deadline: Date.now() + 35000 };
    return client(settings.origin, settings.cleanupKey, send)("reconcile", body, signal);
  };
  return {
    db,
    sandbox,
    signals: signal,
    ledger,
    logs,
    requests,
    send,
    handler,
    post,
    reserve,
    launch,
    cleanup,
  };
}
