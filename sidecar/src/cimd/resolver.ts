import dns from "node:dns/promises";
import https from "node:https";
import { BlockList, isIP } from "node:net";
import { checkServerIdentity } from "node:tls";
import { Denied, now } from "../store/types.ts";

const blocked = new BlockList();
for (const [prefix, bits] of [
  ["0.0.0.0", 8],
  ["10.0.0.0", 8],
  ["100.64.0.0", 10],
  ["127.0.0.0", 8],
  ["168.63.129.16", 32],
  ["169.254.0.0", 16],
  ["172.16.0.0", 12],
  ["192.0.0.0", 24],
  ["192.0.2.0", 24],
  ["192.88.99.0", 24],
  ["192.168.0.0", 16],
  ["198.18.0.0", 15],
  ["198.51.100.0", 24],
  ["203.0.113.0", 24],
  ["224.0.0.0", 3],
  ["2001::", 23],
  ["2001:db8::", 32],
  ["2002::", 16],
  ["3fff::", 20],
] as const)
  blocked.addSubnet(prefix, bits, prefix.includes(":") ? "ipv6" : "ipv4");
const globalIPv6 = new BlockList();
globalIPv6.addSubnet("2000::", 3, "ipv6");
function isPublic(ip: string) {
  if (isIP(ip) === 4) return !blocked.check(ip, "ipv4");
  return isIP(ip) === 6 && globalIPv6.check(ip, "ipv6") && !blocked.check(ip, "ipv6");
}
export interface Registration {
  client_id: string;
  redirect_uris: string[];
}
// Shared metadata may change the destinations authorized for a client.
// Re-fetch when revalidation is required or freshness is ambiguous.
function freshness(headers: import("node:http").IncomingHttpHeaders) {
  const directives = headers["cache-control"]?.toLowerCase().split(",").map(s => s.trim()) ?? [];
  if (directives.some(d => /^(no-store|no-cache|private)\b/.test(d))) return 0;
  const limits = directives.filter(d => /^(s-maxage|max-age)\b/.test(d));
  let ttl = limits.length ? 3600 : 300;
  for (const limit of limits) {
    const seconds = /^(?:s-maxage|max-age)=(\d+)$/.exec(limit)?.[1];
    if (!seconds) return 0;
    ttl = Math.min(ttl, Number(seconds));
  }
  if (!limits.length && headers.expires) {
    const remaining = (Date.parse(headers.expires) - Date.now()) / 1000;
    if (!Number.isFinite(remaining)) return 0;
    ttl = Math.min(ttl, Math.floor(remaining));
  }
  const age = headers.age ?? "0";
  return /^\d+$/.test(age) ? Math.max(0, ttl - Number(age)) : 0;
}

async function download(url: URL, signal: AbortSignal) {
  const hostname = url.hostname.replace(/^\[|\]$/g, "");
  const addresses = isIP(hostname) ? [{ address: hostname }] : await dns.lookup(hostname, { all: true });
  if (!addresses.length || addresses.some((a) => !isPublic(a.address))) throw new Denied();
  signal.throwIfAborted();
  return new Promise<{ doc: Registration; ttl: number }>((resolve, reject) => {
    https
      .get(
        {
          hostname: addresses[0]!.address,
          port: 443,
          path: url.pathname + url.search,
          headers: { Host: url.host, Accept: "application/json" },
          signal,
          agent: false,
          rejectUnauthorized: true,
          servername: isIP(hostname) ? "" : hostname,
          checkServerIdentity: (_, cert) => checkServerIdentity(hostname, cert),
        },
        async (response) => {
          try {
            if (
              response.statusCode !== 200 ||
              !/^application\/json(?:;|$)/i.test(response.headers["content-type"] ?? "")
            )
              throw new Denied();
            const chunks: Buffer[] = [];
            let size = 0;
            for await (const bytes of response) {
              size += bytes.length;
              if (size > 16384) throw new Denied();
              chunks.push(bytes);
            }
            const doc = JSON.parse(Buffer.concat(chunks).toString()) as Registration;
            if (
              doc.client_id !== url.href ||
              !Array.isArray(doc.redirect_uris) ||
              !doc.redirect_uris.every((uri) => typeof uri === "string")
            )
              throw new Denied();
            resolve({ doc, ttl: freshness(response.headers) });
          } catch (error) {
            response.destroy();
            reject(error);
          }
        },
      )
      .on("error", reject);
  });
}

export class RateLimit {
  private counts = new Map<string, number>();
  private minute = 0;
  private total = 0;
  take(key: string, limit: number, global: number) {
    const minute = Math.floor(now() / 60);
    if (minute !== this.minute) {
      this.minute = minute;
      this.total = 0;
      this.counts.clear();
    }
    if (this.total >= global) return false;
    const used = this.counts.get(key) ?? 0;
    if (used >= limit) return false;
    this.total++;
    this.counts.set(key, used + 1);
    return true;
  }
}

export function allowedClient(allowed: string[], id: string) {
  return !allowed.length || allowed.some((entry) => entry === id || (entry.endsWith("/") && id.startsWith(entry)));
}

export class Resolver {
  private allowed: string[];
  private cache = new Map<string, { doc?: Registration; until: number }>();
  private limits = new RateLimit();
  constructor(allowed: string[]) {
    this.allowed = allowed;
  }
  async resolve(id: string, source: string) {
    const url = URL.parse(id);
    if (
      !url ||
      url.protocol !== "https:" ||
      url.port ||
      url.username ||
      url.password ||
      id.includes("#") ||
      url.href !== id ||
      url.pathname === "/" ||
      id.length > 2048 ||
      !allowedClient(this.allowed, id)
    )
      throw new Denied();
    const hit = this.cache.get(id);
    this.cache.delete(id);
    if (hit && hit.until > now()) {
      this.cache.set(id, hit);
      if (!hit.doc) throw new Denied();
      return hit.doc;
    }
    if (!this.limits.take(source, 30, 300)) throw new Denied();
    const controller = new AbortController();
    let timer: NodeJS.Timeout | undefined;
    try {
      const timeout = new Promise<never>((_, reject) => {
        timer = setTimeout(() => {
          controller.abort();
          reject(new Denied());
        }, 5000);
      });
      const { doc, ttl } = await Promise.race([download(url, controller.signal), timeout]);
      if (ttl > 0) this.cache.set(id, { doc, until: now() + ttl });
      return doc;
    } catch {
      this.cache.set(id, { until: now() + 15 });
      throw new Denied();
    } finally {
      clearTimeout(timer);
      if (this.cache.size > 512) this.cache.delete(this.cache.keys().next().value!);
    }
  }
}
