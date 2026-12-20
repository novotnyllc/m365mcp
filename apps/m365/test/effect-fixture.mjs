import assert from "node:assert/strict";
import { digest } from "@m365mcp/broker/src/clients.ts";
import { Signals } from "@m365mcp/broker/src/signals.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes, rights, delegatedScopes } from "@m365mcp/graph/src/catalog.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { cursors } from "../src/cursors.ts";
import { effects, newIntentId } from "../src/effects.ts";

export const send = { op: "mail.send", args: {
  to: ["recipient@example.test"], bcc: ["hidden@example.test"], subject: "Private subject",
  body: '</pre><img src="https://example.test"><script>bad()</script>',
} };
export const accepted = () => new Response(null, { status: 202 });

export function setup(t, reads = [], changes = [], permissions = []) {
  const f = fixture(t);
  const { sql, db } = f.db;
  t.after(() => db.close());
  const extras = [...permissions, ...reads.map(r => r.right), ...changes.map(r => r.change.right)];
  const combined = [...rights, ...extras];
  const scopes = [...new Set([...delegatedScopes, ...extras.flatMap(right => right.scopes)])];
  Object.assign(f.options, { rights: combined, baseScopes, audience: "https://graph.microsoft.com" });
  Object.assign(f.tenant, { rights: combined.map(r => r.id), reviewed: scopes, approved: scopes });
  const calls = [];
  const login = f.upstream.fetch;
  f.graph = accepted;
  f.upstream.fetch = request => {
    if (new URL(request.url).origin === f.options.audience) {
      calls.push(request);
      return f.graph(request);
    }
    return login(request);
  };
  let reader;
  function restart() {
    const keys = new Keyring(f.env, f.options.audience);
    const pages = cursors(sql, keys);
    reader = new MailReader(grant => pages.store(grant, "mail"), sql, reads);
    f.options.signals = new Signals(f.db);
    const ledger = effects(sql, keys, reader, changes, f.options.signals);
    Object.assign(f.options, ledger, {
      invalidate(lineage, retire) {
        reader.invalidate(lineage);
        pages.invalidate(lineage);
        ledger.invalidate(lineage, retire);
      },
    });
    f.restart();
    return ledger;
  }
  const ledger = restart();
  async function connect(selected = [send.op], prior) {
    const { access_token: access } = await f.connect(selected, prior);
    let grant;
    f.options.handle = async (_, live) => {
      grant = live;
      return new Response(null);
    };
    assert.equal((await f.call(access)).status, 200);
    return {
      access, grant,
      read: (op, args = {}) => reader.read(grant, op, args),
      propose: (request = send, intentId = newIntentId()) =>
        f.options.propose(grant, { ...request, intentId, rev: grant.rev }),
      status: id => f.options.status(grant, id),
    };
  }
  async function preview({ approvalUrl }, claims, language) {
    const first = await f.broker.fetch(new Request(approvalUrl));
    assert.equal(first.status, 200);
    assert.ok(!(await first.clone().text()).includes(send.args.subject));
    const callback = f.callback(await f.consent(first), claims);
    if (language) callback.headers.set("Accept-Language", language);
    return f.broker.fetch(callback);
  }
  function row(id) {
    return sql.exec("SELECT * FROM m365_effects WHERE id=?", digest(id)).one();
  }
  return { f, connect, preview, calls, row, sql, restart, ledger };
}
