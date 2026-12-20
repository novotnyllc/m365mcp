import { Buffer } from "node:buffer";
import { digest, opaque } from "@m365mcp/broker/src/clients.ts";
import type { Keyring } from "@m365mcp/broker/src/state.ts";
import { GraphError, type CursorStore, type GraphGrant } from "@m365mcp/graph/src/transport.ts";

export function cursors(sql: SqlStorage, keys: Keyring) {
  sql.exec(`CREATE TABLE IF NOT EXISTS m365_cursors(
    id TEXT PRIMARY KEY, lineage TEXT NOT NULL, expires INTEGER NOT NULL, body TEXT NOT NULL);
    CREATE INDEX IF NOT EXISTS cursor_lineage ON m365_cursors(lineage);
    CREATE INDEX IF NOT EXISTS cursor_expiry ON m365_cursors(expires)`);

  function expire(now: number) {
    sql.exec("DELETE FROM m365_cursors WHERE expires <= ?", now);
  }

  function store(grant: GraphGrant, purpose: "discovery" | "mail" | "search"): CursorStore {
    const { identity, clientId, lineage, generation, revision, rev, policyVersion } = grant;
    const aad = (id: string, expires: number) => [
      "m365:cursor:v1", purpose, id, expires, clientId, identity.tid, identity.oid,
      lineage, generation, revision, rev, policyVersion,
    ];
    return {
      async put(owner, value, expires, recheck) {
        const now = Date.now();
        if (owner !== lineage || !Number.isSafeInteger(expires) || expires <= now || expires > now + 600_000) {
          throw new GraphError("invalid_cursor");
        }
        if (Buffer.byteLength(value) > 16_384) throw new GraphError("too_large");
        expire(now);
        const usage = sql.exec<{ total: number; owned: number }>(
          "SELECT count(*) AS total, count(*) FILTER (WHERE lineage=?) AS owned FROM m365_cursors", lineage,
        ).one();
        if (usage.owned >= 128 || usage.total >= 2048) throw new GraphError("throttled");
        const cursor = opaque();
        const id = digest(cursor);
        const body = keys.seal(aad(id, expires), value);
        recheck();
        sql.exec("INSERT INTO m365_cursors VALUES (?, ?, ?, ?)", id, lineage, expires, body);
        return cursor;
      },
      async get(owner, cursor) {
        if (owner !== lineage) return;
        grant.recheck();
        const id = digest(cursor);
        const row = sql.exec<{ expires: number; body: string }>(
          "SELECT expires, body FROM m365_cursors WHERE id=? AND lineage=? AND expires>?", id, lineage, Date.now(),
        ).toArray()[0];
        if (!row) return;
        try {
          return keys.open<string>(aad(id, row.expires), row.body);
        } catch {
          throw new GraphError("invalid_cursor");
        }
      },
    };
  }

  return {
    store,
    expire,
    invalidate(lineage: string) {
      sql.exec("DELETE FROM m365_cursors WHERE lineage=?", lineage);
    },
    nextExpiry() {
      return sql.exec<{ next: number | null }>("SELECT min(expires) AS next FROM m365_cursors").one().next;
    },
  };
}
