import { afterEach, expect, test, vi } from "vitest";
import { parseConfig } from "../src/config.ts";
import { Grants } from "../src/store/grants.ts";
import { Denied, ReplayDenied, Unavailable } from "../src/store/types.ts";
import { challenge } from "../src/crypto/pkce.ts";
import { issue, verify } from "../src/crypto/tokens.ts";
import { env, tid, oid } from "./fixtures.ts";
import { Memory } from "./memory.ts";

const config = parseConfig(env);
const verifier = "x".repeat(43);
const auth = {
  tid,
  oid,
  client_id: "https://example.org/app",
  redirect_uri: "https://example.org/cb",
  challenge: challenge(verifier),
  preset: "Read-Only",
  scopes: ["test"],
};
const tokens = {
  access: "privateBearer",
  refresh: "privateRefresh",
  expires: () => Math.floor(Date.now() / 1000) + 3600,
};
async function setup() {
  vi.useFakeTimers();
  const db = new Memory();
  const refresh = vi.fn(async () => ({ access: "changed", refresh: tokens.refresh, expires: tokens.expires() }));
  const grants = new Grants(config, db, () => true, refresh);
  const code = await grants.code(auth, { ...tokens, expires: tokens.expires() });
  const redeem = () => grants.redeem(code, auth.client_id, auth.redirect_uri, verifier);
  return { db, grants, refresh, redeem, code };
}
async function expectOrdinaryDenial(request: Promise<unknown>) {
  await expect(request).rejects.toThrow(Denied);
  await expect(request).rejects.not.toThrow(ReplayDenied);
}
afterEach(() => {
  vi.useRealTimers();
});

test("50 racing code exchanges yield one winner and revoke the family", async () => {
  const { db, grants, redeem } = await setup();
  const results = await Promise.allSettled(Array.from({ length: 50 }, redeem));
  const winners = results.filter((r) => r.status === "fulfilled");
  expect(winners).toHaveLength(1);
  expect(results.filter((r) => r.status === "rejected" && r.reason instanceof ReplayDenied)).toHaveLength(1);
  expect([...db.rows.values()].map((d) => d.status)).toEqual(["revoked"]);
  await expect(grants.session(winners[0]!.value.access_token)).rejects.toThrow();
});

test.each(["consumed", "expired tombstone", "rotated grant"])(
  "only a replay with the original code and request binding revokes the family (%s)",
  async (state) => {
    const { db, grants, redeem, code } = await setup();
    const id = verify(config, "code", code)!.id;
    const pk = "grant:" + id;
    const first = await redeem();
    const pair = state === "rotated grant" ? await grants.rotate(first.refresh_token, auth.client_id) : first;
    expect(db.rows.get(pk + "/code")?.status).toBe("consumed");
    if (state !== "consumed") {
      vi.advanceTimersByTime(61000);
      expect(db.rows.delete(pk + "/code")).toBe(true);
    }
    const session = await grants.session(pair.access_token);
    const rows = JSON.stringify([...db.rows.values()]);
    for (const value of [code, auth.redirect_uri, verifier, auth.challenge]) expect(rows).not.toContain(value);
    for (const [raw, client, redirect, candidate] of [
      [code, "other", auth.redirect_uri, verifier],
      [code, auth.client_id, auth.redirect_uri + "/other", verifier],
      [code, auth.client_id, auth.redirect_uri, "y".repeat(43)],
      [code, auth.client_id, auth.redirect_uri, "short"],
      [issue(config, "code", id).raw, auth.client_id, auth.redirect_uri, verifier],
    ] as const) {
      await expectOrdinaryDenial(grants.redeem(raw, client, redirect, candidate));
      expect(JSON.stringify([...db.rows.values()])).toBe(rows);
      expect(await grants.session(pair.access_token)).toBe(session);
    }

    await expect(redeem()).rejects.toThrow(ReplayDenied);
    await expectOrdinaryDenial(redeem());
    expect([...db.rows.values()].map((d) => d.status)).toEqual(["revoked"]);
    await expect(grants.session(pair.access_token)).rejects.toThrow(Denied);
    await expect(grants.rotate(pair.refresh_token, auth.client_id)).rejects.toThrow(Denied);
  },
);

test("a write conflict without a winning grant leaves the code redeemable", async () => {
  const { db, redeem } = await setup();
  db.conflict = true;
  await expectOrdinaryDenial(redeem());
  await expect(redeem()).resolves.toHaveProperty("access_token");
});

test("a proven replay evicts warm sessions even if the revocation acknowledgement is lost", async () => {
  const { db, redeem, grants } = await setup();
  const pair = await redeem();
  await grants.session(pair.access_token);
  const batch = db.batch.bind(db);
  vi.spyOn(db, "batch").mockImplementationOnce(async (pk, ops) => {
    expect(await batch(pk, ops)).toBe(true);
    throw new Unavailable();
  });
  await expect(redeem()).rejects.toThrow(Unavailable);
  expect([...db.rows.values()].map(d => d.status)).toEqual(["revoked"]);
  await expect(grants.session(pair.access_token)).rejects.toThrow(Denied);
});

test("an unsuccessful replay revocation reports a storage failure", async () => {
  const { db, redeem } = await setup();
  await redeem();
  const conflict = vi.spyOn(db, "batch").mockResolvedValue(false);
  await expect(redeem()).rejects.toThrow(Unavailable);
  conflict.mockRestore();
  await expect(redeem()).rejects.toThrow(ReplayDenied);
});

test("an unproven grant survives a stale code read and a conflicting redemption", async () => {
  const { db, redeem, grants } = await setup();
  const stale = [...db.rows.values()][0]!;
  const pair = await redeem();
  const key = stale.pk + "/grant";
  const grant = db.rows.get(key)!;
  expect(grant.code_replay_proof).toBeTruthy();
  delete grant.code_replay_proof;
  vi.spyOn(db, "read").mockResolvedValueOnce(stale);
  await expectOrdinaryDenial(redeem());
  expect(db.rows.get(key)).toBe(grant);
  await expectOrdinaryDenial(redeem());
  expect(db.rows.get(key)).toBe(grant);
  // Stripping the proof also invalidates the grant envelope.
  await expect(grants.session(pair.access_token)).rejects.toThrow();
});

test("application rejects expired code even before asynchronous deletion", async () => {
  const { redeem } = await setup();
  vi.advanceTimersByTime(60000);
  await expect(redeem()).rejects.toThrow();
});

test("rotating refresh, cross-instance survival, 412, grace and family eviction", async () => {
  const { db, grants, refresh, redeem } = await setup();
  const pair = await redeem();
  expect(JSON.stringify([...db.rows.values()])).not.toMatch(/privateBearer|privateRefresh/);
  const cold = new Grants(config, db, () => true, refresh);
  expect((await cold.session(pair.access_token)).access).toBe(tokens.access);
  db.conflict = true;
  const rotate = () => grants.rotate(pair.refresh_token, auth.client_id);
  const [a, b] = await Promise.all([rotate(), rotate()]);
  expect(a).toEqual(b);
  expect(a.refresh_token).not.toBe(pair.refresh_token);
  expect((await grants.session(a.access_token)).access).toBe("changed");
  vi.advanceTimersByTime(31000);
  await expect(rotate()).rejects.toThrow(ReplayDenied);
  await expect(grants.session(a.access_token)).rejects.toThrow();
  expect([...db.rows.values()].map((d) => d.status)).toEqual(["revoked"]);
  vi.advanceTimersByTime(30000);
  await expect(cold.session(pair.access_token)).rejects.toThrow();
});

test("reusing a purged refresh token after grace revokes the rotated family only for its client", async () => {
  const { db, grants, redeem } = await setup();
  const first = await redeem();
  const next = await grants.rotate(first.refresh_token, auth.client_id);
  vi.advanceTimersByTime(31000);
  for (const [key, row] of db.rows) if (row.status === "retired") db.rows.delete(key);
  await expectOrdinaryDenial(grants.rotate(first.refresh_token, "other"));
  await grants.session(next.access_token);
  await expect(grants.rotate(first.refresh_token, auth.client_id)).rejects.toThrow(ReplayDenied);
  await expectOrdinaryDenial(grants.session(next.access_token));
});

test("warm cache checks policy each time, idle expiry enforced", async () => {
  const { db, refresh, redeem, grants } = await setup();
  const pair = await redeem();
  const allowed = vi.fn(() => true);
  const cache = new Grants(config, db, allowed, refresh);
  await cache.session(pair.access_token);
  const calls = db.calls;
  await cache.session(pair.access_token);
  expect(db.calls).toBe(calls);
  allowed.mockReturnValue(false);
  await expect(cache.session(pair.access_token)).rejects.toThrow();
  expect([...db.rows.values()].map((d) => d.status)).toEqual(["revoked"]);
  const next = await setup();
  const other = await next.redeem();
  vi.advanceTimersByTime(90 * 86400 * 1000);
  await expect(next.grants.rotate(other.refresh_token, auth.client_id)).rejects.toThrow();
  await expect(grants.session(pair.access_token)).rejects.toThrow();
});

test("consent binds cookie and CSRF, expires in storage and consumes once", async () => {
  const { grants } = await setup();
  const txn = issue(config, "txn_cookie");
  const data = { ...auth, csrf: "antiforgery", label: "account", refresh: "opaque" };
  await grants.saveConsent(txn, data);
  await expect(grants.consent(issue(config, "txn_cookie", txn.id))).rejects.toThrow();
  await expect(grants.consent(txn, "wrong")).rejects.toThrow();
  await expect((await grants.consent(txn)).consume()).rejects.toThrow();
  const first = await grants.consent(txn, data.csrf);
  const second = await grants.consent(txn, data.csrf);
  const approvals = await Promise.allSettled([first.consume(), second.consume()]);
  expect(approvals.filter((r) => r.status === "fulfilled")).toHaveLength(1);
  const other = issue(config, "txn_cookie");
  await grants.saveConsent(other, data);
  vi.advanceTimersByTime(600000);
  await expect(grants.consent(other)).rejects.toThrow();
});
test("access refresh is single flight and revocation is immediate", async () => {
  const { grants, refresh, redeem } = await setup();
  const pair = await redeem();
  vi.advanceTimersByTime(3550000);
  const sessions = await Promise.all([grants.session(pair.access_token), grants.session(pair.access_token)]);
  expect(sessions.map((s) => s.access)).toEqual(["changed", "changed"]);
  expect(refresh).toHaveBeenCalledTimes(1);
  await grants.revoke(pair.refresh_token);
  await expect(grants.session(pair.access_token)).rejects.toThrow();
});

test("rotation preserves transient failures and revokes permanent identity failures", async () => {
  const { grants, refresh, db, redeem } = await setup();
  const pair = await redeem();
  const rotate = () => grants.rotate(pair.refresh_token, auth.client_id);
  refresh.mockRejectedValueOnce(new Unavailable());
  await expect(rotate()).rejects.toThrow(Unavailable);
  expect((await grants.session(pair.access_token)).access).toBe("privateBearer");
  refresh.mockRejectedValueOnce(new Denied());
  await expectOrdinaryDenial(rotate());
  expect([...db.rows.values()].map((d) => d.status)).toEqual(["revoked"]);
  await expect(grants.session(pair.access_token)).rejects.toThrow(Denied);
});
test("absolute ceiling precedes grant and access token expiry", async () => {
  const { db, refresh } = await setup();
  const grants = new Grants({ ...config, ABSOLUTE_GRANT_TTL_S: 2 }, db, () => true, refresh);
  const code = await grants.code(auth, { ...tokens, expires: tokens.expires() });
  const pair = await grants.redeem(code, auth.client_id, auth.redirect_uri, verifier);
  expect(pair.expires_in).toBe(2);
  await grants.session(pair.access_token);
  vi.advanceTimersByTime(2000);
  await expect(grants.session(pair.access_token)).rejects.toThrow();
  await expect(grants.rotate(pair.refresh_token, auth.client_id)).rejects.toThrow();
});

test("cold loads coalesce and unrelated grant rotation does not restart them", async () => {
  const { db, grants, redeem } = await setup();
  const pair = await redeem();
  const code = await grants.code(auth, { ...tokens, expires: tokens.expires() });
  const other = await grants.redeem(code, auth.client_id, auth.redirect_uri, verifier);
  const gate = Promise.withResolvers<void>();
  const read = db.read.bind(db);
  let firstPk: string | undefined,
    reads = 0;
  vi.spyOn(db, "read").mockImplementation(async (pk, id) => {
    firstPk ??= pk;
    if (pk === firstPk) {
      reads++;
      await gate.promise;
    }
    return read(pk, id);
  });
  const pending = Array.from({ length: 4 }, () => grants.session(pair.access_token));
  await grants.rotate(other.refresh_token, auth.client_id);
  gate.resolve();
  expect(await Promise.all(pending)).toHaveLength(4);
  expect(reads).toBe(2);
});
test.each(["rotate", "revoke", "rotate then revoke"])("delayed same-family access during %s", async (action) => {
  const { db, grants, redeem, refresh } = await setup();
  const pair = await redeem();
  const gate = Promise.withResolvers<void>();
  const blocked = Promise.withResolvers<void>();
  const read = db.read.bind(db);
  let accessReads = 0;
  vi.spyOn(db, "read").mockImplementation(async (pk, id) => {
    const value = await read(pk, id);
    if (value?.type === "access") {
      accessReads++;
      blocked.resolve();
      await gate.promise;
    }
    return value;
  });
  const pending = Promise.allSettled(Array.from({ length: 4 }, () => grants.session(pair.access_token)));
  await blocked.promise;
  const current = action === "revoke" ? pair : await grants.rotate(pair.refresh_token, auth.client_id);
  if (action !== "rotate") await grants.revoke(current.refresh_token);
  gate.resolve();
  const results = await pending;
  if (action === "rotate") {
    for (const result of results)
      expect(result).toMatchObject({ status: "fulfilled", value: { access: "changed" } });
    expect((await grants.session(pair.access_token)).access).toBe("changed");
    expect(accessReads).toBe(2);
    expect(refresh).toHaveBeenCalledTimes(1);
  } else {
    for (const result of results) expect(result).toMatchObject({ status: "rejected", reason: expect.any(Denied) });
    await expect(grants.session(pair.access_token)).rejects.toThrow(Denied);
    expect(accessReads).toBe(1);
  }
});

test("lost grant-revocation acknowledgements still purge action state in bounded batches", async () => {
  const { db, grants } = await setup();
  const code = await grants.code({ ...auth, preset: "p2.synthetic" }, { ...tokens, expires: tokens.expires() });
  const pair = await grants.redeem(code, auth.client_id, auth.redirect_uri, verifier);
  const pk = (await grants.session(pair.access_token)).pk;
  const action = "actions:" + pk;
  const grant = db.rows.get(pk + "/grant")!;
  // Include consumed records that are still awaiting asynchronous TTL deletion.
  for (const id of ["index", ...Array.from({ length: 130 }, (_, i) => String(i))])
    db.rows.set(action + "/" + id, { ...grant, pk: action, id, type: "action", _etag: crypto.randomUUID() });
  const batch = db.batch.bind(db);
  vi.spyOn(db, "batch").mockImplementation(async (key, changes) => {
    expect(changes.length).toBeLessThanOrEqual(100);
    const ok = await batch(key, changes);
    if (key === pk && ok) throw new Unavailable();
    return ok;
  });
  await expect(grants.revoke(pair.access_token)).rejects.toThrow(Unavailable);
  expect(db.rows.get(pk + "/grant")?.status).toBe("revoked");
  expect([...db.rows.values()].filter(d => d.type === "action" && d.box)).toHaveLength(0);
});

test("legitimate concurrent grant checks retry a stale ETag after authoritative hydration", async () => {
  const { grants, db, redeem } = await setup();
  const { access_token } = await redeem();
  const grant = await grants.session(access_token);
  const batch = db.batch.bind(db);
  vi.spyOn(db, "batch").mockImplementationOnce(async (pk, changes) => {
    await grants.authoritative(access_token);
    return batch(pk, changes);
  });
  await expect(grants.authoritative(access_token)).resolves.toMatchObject({ status: "active" });
  const sessions = await Promise.all(Array.from({ length: 4 }, () => grants.authoritative(access_token)));
  expect(sessions.map(row => row.pk)).toEqual(Array(4).fill(grant.pk));
});

test("a grant conflict rechecks current revocation before allowing any operation", async () => {
  const { grants, db, redeem } = await setup();
  const { access_token } = await redeem();
  const grant = await grants.session(access_token);
  const batch = db.batch.bind(db);
  vi.spyOn(db, "batch").mockImplementationOnce(async (pk, changes) => {
    await grants.revoke(access_token);
    return batch(pk, changes);
  });
  await expect(grants.authoritative(access_token)).rejects.toThrow(Denied);
  expect((await db.read(grant.pk, "grant"))?.status).toBe("revoked");
});

test("grant check distinguishes unavailable storage from definitive revocation", async () => {
  const { grants, db, redeem } = await setup();
  const { access_token } = await redeem();
  await grants.session(access_token);
  const batch = vi.spyOn(db, "batch").mockResolvedValue(false);
  await expect(grants.authoritative(access_token)).rejects.toThrow(Unavailable);
  expect(batch).toHaveBeenCalledTimes(5);
  batch.mockClear().mockRejectedValueOnce(new Unavailable());
  await expect(grants.authoritative(access_token)).rejects.toThrow(Unavailable);
  expect(batch).toHaveBeenCalledTimes(1);
});
