import { PROGRAM_SEAL, PROGRAM_WASM_SHA256 } from "../src/program-version.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { programs, ProgramFuelExhausted } from "../src/loader.ts";
import { programRight } from "../src/program-policy.ts";

const grant = {
  identity: { tid: "test", oid: "test" }, lineage: "one", rev: "revision", rights: [...rights, programRight],
  recheck() {},
  dispatch(id, prepare) {
    assert.equal(id, "mail.read");
    return prepare("fixture")();
  },
};
const input = { rev: grant.rev, code: "return {data:null}", reads: ["mail.list"] };
const request = JSON.stringify({ op: "mail.list", args: {} });
const result = '{"data":null}';
const enabled = { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "5" };

function fixture(t, execute, reader) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = { exec: (q, ...args) => db.prepare(q).all(...args) };
  const storage = { sql, async sync() {} };
  const loads = [], disposed = [], handles = [];
  const LOADER = {
    load(config) {
      loads.push({ config, ...sql.exec("SELECT used FROM program_budget")[0] });
      return { [Symbol.dispose]() { handles.push("worker"); }, getEntrypoint(name, options) {
        assert.equal(name, undefined);
        assert.deepEqual(options, { limits: { cpuMs: 50, subRequests: 10 } });
        return { [Symbol.dispose]() { handles.push("guest"); }, run: (read, source) => Object.assign(execute(read, source), { [Symbol.dispose]() { disposed.push(true); } }) };
      } };
    },
  };
  const mail = reader ? { pageExpiry: () => Infinity, ...reader } : new MailReader(() => assert.fail("unexpected cursor"), sql);
  const runner = (env = enabled, signals) => programs(storage, { LOADER, ...env }, mail, () => ({ "main.js": "trusted" }), signals);
  return { loads, disposed, handles, runner, mail, sql, storage };
}

test("operator and grant gates precede reservation, admission survives restart", async t => {
  const { runner, loads, disposed, handles, sql } = fixture(t, async () => result);
  const signal = new AbortController().signal;
  for (const env of [
    {}, { ...enabled, PROGRAMS_VERIFIED: PROGRAM_WASM_SHA256 },
    { ...enabled, PROGRAMS_VERIFIED: PROGRAM_WASM_SHA256 + "." + "0".repeat(64) },
    { ...enabled, PROGRAMS_VERIFIED: "true" }, { ...enabled, PROGRAMS_VERIFIED: "0".repeat(64) },
    { ...enabled, LOADER: undefined }, { ...enabled, PROGRAMS_VERIFIED: "1" },
    ...["", "0", "-1", "001", "1001", "1e1", 5].map(n => ({ ...enabled, PROGRAMS_MONTHLY_LIMIT: n })),
  ]) {
    const host = runner(env);
    assert.equal(host.enabled, false);
    await assert.rejects(host.run(grant, input, signal), { code: "unavailable" });
  }
  const host = runner();
  assert.equal(rights[0].revision, "2");
  for (const limited of [rights, [programRight], [...rights, { ...programRight, mode: "direct" }],
    ...[{ revision: "1" }, { scopes: [] }, { scopes: ["Mail.Read", "Mail.Send"] }, { mode: "other" },
      { limits: "changed" }, { effect: "write" }].map(patch => [{ ...rights[0], ...patch }, programRight])]) {
    await assert.rejects(host.run({ ...grant, rights: limited }, input, signal), { code: "unavailable" });
  }
  await assert.rejects(host.run(grant, input, AbortSignal.abort()), { code: "unavailable" });
  assert.equal(loads.length, 0);
  await host.run(grant, input, signal);
  assert.equal(loads[0].used, 1);
  const { config } = loads[0];
  assert.equal(config.globalOutbound, null);
  assert.deepEqual(config.modules, { "main.js": "trusted" });
  assert.deepEqual(config.env, {});
  assert.deepEqual(config.limits, { cpuMs: 50, subRequests: 10 });
  assert.ok(config.compatibilityFlags.includes("disallow_importable_env"));
  assert.ok(config.compatibilityFlags.includes("no_nodejs_compat_v2"));
  await assert.rejects(runner({ ...enabled, PROGRAMS_MONTHLY_LIMIT: "1" }).run(grant, input, signal),
    { code: "throttled" });
  sql.exec("UPDATE program_budget SET month='9999-12'");
  await assert.rejects(host.run(grant, input, signal), { code: "throttled" });
  sql.exec("UPDATE program_budget SET month='2000-01'");
  await host.run(grant, input, signal);
  assert.deepEqual(loads.map(load => load.used), [1, 1]);
  assert.equal(disposed.length, 2);
  assert.deepEqual(handles, ["guest", "worker", "guest", "worker"]);
});

test("the host rejects non-string RPC, duplicate keys, oversized pages and transport retries", async t => {
  for (const bad of [null, () => {}, {}, '{"op":"mail.list","args":{},"args":{}}', request + " ".repeat(4096)]) {
    let starts = 0;
    const { runner } = fixture(t, async read => {
      await read(bad).catch(() => {});
      return result;
    }, { read() { starts++; } });
    await assert.rejects(runner().run(grant, input, new AbortController().signal), { code: "unavailable" });
    assert.equal(starts, 0);
  }
  for (const kind of ["bytes", "attempts"]) {
    let starts = 0;
    const { runner } = fixture(t, async read => {
      for (let i = 0; i < 8; i++) await read(request);
      return result;
    }, {
      async read(scoped) {
        const size = kind === "bytes" ? 33000 : 0;
        for (let attempt = 0; attempt < (size ? 1 : 3); attempt++) {
          await scoped.dispatch("mail.read", () => async () => { starts++; });
        }
        return { items: [{ subject: "x".repeat(size) }], complete: true };
      },
    });
    await assert.rejects(runner().run(grant, input, new AbortController().signal), { code: "unavailable" });
    assert.equal(starts, kind === "bytes" ? 4 : 8);
  }
});

test("disconnect aborts only this program's live request and disposes the RPC promise", async t => {
  const started = Promise.withResolvers();
  const finish = Promise.withResolvers();
  const signals = [];
  t.mock.method(globalThis, "fetch", async req => {
    signals.push(req.signal);
    if (signals.length === 2) started.resolve();
    await finish.promise;
    return Response.json({ value: [] });
  });
  let retained;
  const { runner, disposed, mail } = fixture(t, async read => {
    retained = read;
    await read(request);
    return result;
  });
  const controller = new AbortController();
  const direct = mail.read(grant, "mail.list", {});
  const host = runner();
  const program = host.run(grant, input, controller.signal);
  await started.promise;
  host.invalidate("unrelated");
  assert.deepEqual(signals.map(s => s.aborted), [false, false]);
  controller.abort();
  await assert.rejects(program, { code: "unavailable" });
  assert.deepEqual(signals.map(s => s.aborted), [false, true]);
  assert.equal(disposed.length, 1);
  finish.resolve();
  assert.deepEqual(await direct, { complete: true, items: [] });
  await assert.rejects(retained(request), { code: "unavailable" });
  assert.equal(signals.length, 2);
});

test("untrusted RPC results are disposed and a revoked grant cannot release guest output", async t => {
  let closed = false;
  const { runner } = fixture(t, async () => ({ [Symbol.dispose]() { closed = true; } }));
  await assert.rejects(runner().run(grant, input, new AbortController().signal), { code: "invalid_arguments" });
  assert.ok(closed);

  let valid = true;
  const live = { ...grant, recheck() { if (!valid) throw Error("withdrawn"); } };
  const late = fixture(t, async () => { valid = false; return result; });
  await assert.rejects(late.runner().run(live, input, new AbortController().signal), { code: "unavailable" });
});

test("a late deadline timer cannot let a second program displace a pending read", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const finish = Promise.withResolvers();
  let outstanding;
  t.mock.method(globalThis, "fetch", async req => {
    outstanding = req.signal;
    await finish.promise;
    return Response.json({ value: [] });
  });
  const { runner, disposed, loads } = fixture(t, async read => {
    if (loads.length === 1) await read(request);
    return result;
  });
  const host = runner();
  const signal = new AbortController().signal;
  const first = assert.rejects(host.run(grant, input, signal), { code: "unavailable" });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(outstanding.aborted, false);
  now += 5001;
  const contender = host.run({ ...grant, lineage: "other" }, input, signal);
  await assert.rejects(contender, { code: "throttled" });
  assert.equal(outstanding.aborted, true);
  await first;
  assert.equal(disposed.length, 1);
  finish.resolve();
  await host.run(grant, input, signal);
  assert.deepEqual(loads.map(load => load.used), [1, 2]);
});

test("only an on-time trusted trap is fuel evidence and source travels as RPC data", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  for (const reason of ["fuel", "expired", "error", "empty"]) {
    const { loads, runner } = fixture(t, async (_, source) => {
      assert.equal(source, input.code);
      if (reason === "expired") now += 5001;
      if (reason === "error") throw Error("fuel");
      return reason === "empty" ? "" : "fuel";
    });
    await assert.rejects(runner().run(grant, input, new AbortController().signal), error =>
      error.code === "unavailable" && (error instanceof ProgramFuelExhausted) === (reason === "fuel"));
    assert.deepEqual(loads[0].config.modules, { "main.js": "trusted" });
  }
});

test("reservation sync precedes load and observes revocation, cancellation, expiry and write failure", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  for (const reason of ["valid", "revoke", "abort", "expired", "write failed", "sync threw"]) {
    const confirmation = Promise.withResolvers();
    const { runner, loads, storage, sql } = fixture(t, async () => result);
    storage.sync = () => {
      if (reason === "sync threw") throw Error();
      return confirmation.promise;
    };
    const controller = new AbortController();
    let valid = true;
    const live = { ...grant, recheck() { if (!valid) throw Error(); } };
    const host = runner();
    const started = host.run(live, input, controller.signal);
    assert.equal(sql.exec("SELECT used FROM program_budget")[0].used, 1);
    assert.equal(loads.length, 0);
    if (reason !== "sync threw") await assert.rejects(host.run(grant, input, controller.signal), { code: "throttled" });
    if (reason === "revoke") valid = false;
    if (reason === "expired") now += 5001;
    if (reason === "abort") controller.abort();
    if (reason === "write failed") confirmation.reject(Error());
    else if (reason !== "abort") confirmation.resolve();
    if (reason === "valid") await started;
    else await assert.rejects(started, { code: "unavailable" });
    confirmation.resolve();
    await new Promise(resolve => setImmediate(resolve));
    assert.equal(loads.length, reason === "valid" ? 1 : 0);
    await assert.rejects(runner({ ...enabled, PROGRAMS_MONTHLY_LIMIT: "1" }).run(grant, input, new AbortController().signal),
      { code: "throttled" });
  }
});

test("guest counters start after durable admission and never receive request data", async t => {
  const counts = [];
  const signals = { count(...args) { counts.push(args); } };
  const responses = [result, "fuel", ""];
  const { runner, storage } = fixture(t, async () => responses.shift());
  const host = runner({ ...enabled, PROGRAMS_MONTHLY_LIMIT: "4" }, signals);
  const signal = new AbortController().signal;
  await assert.rejects(host.run({ ...grant, rights }, input, signal));
  storage.sync = async () => { throw Error("storage unavailable"); };
  await assert.rejects(host.run(grant, input, signal));
  storage.sync = async () => {};
  await host.run(grant, input, signal);
  await assert.rejects(host.run(grant, input, signal), ProgramFuelExhausted);
  await assert.rejects(host.run(grant, input, signal));
  await assert.rejects(host.run(grant, input, signal), { code: "throttled" });
  assert.deepEqual(counts, [
    ["guest_denied"], ["guest_failed"], ["guest_start"], ["guest_start"], ["guest_limit"],
    ["guest_start"], ["guest_failed"], ["guest_limit"],
  ]);
});

for (const limit of [12, 300]) {
  test("failed launches spend the last of " + limit + " shared reservations until UTC rollover", async t => {
    t.mock.timers.enable({ apis: ["Date"], now: Date.parse("2026-12-31T23:59:59.900Z") });
    const { runner, loads, sql } = fixture(t, async () => {
      if (loads.length === 1) throw new Error("synthetic startup failure");
      return result;
    });
    const env = { ...enabled, PROGRAMS_MONTHLY_LIMIT: String(limit) };
    const run = lineage => runner(env).run({ ...grant, lineage }, input, new AbortController().signal);
    runner(env);
    sql.exec("INSERT INTO program_budget VALUES(1, ?, ?)", "2026-12", limit - 1);
    await assert.rejects(run("prior"), { code: "unavailable" });
    await assert.rejects(run("new"), { code: "throttled" });
    assert.deepEqual(loads.map(load => load.used), [limit]);
    t.mock.timers.tick(100);
    await run("new");
    assert.deepEqual(loads.map(load => load.used), [limit, 1]);
    assert.equal(sql.exec("SELECT month FROM program_budget")[0].month, "2027-01");
  });
}
