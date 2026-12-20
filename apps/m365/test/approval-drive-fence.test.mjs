import assert from "node:assert/strict";
import { test } from "node:test";
import { digest } from "@m365mcp/broker/src/clients.ts";
import { oid, other, tid } from "@m365mcp/broker/test/flow.mjs";
import { homeChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { createDocument, documentMime } from "@m365mcp/graph/src/documents.ts";
import { driveRootGet, officeReads, reads } from "@m365mcp/graph/src/reads/files.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const driveId = "b!drive";
const root = { id: "root-opaque", root: {}, folder: {}, parentReference: { driveId },
  sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
    webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" } };

function fixture(t, change) {
  const op = change.right.id;
  const create = op.endsWith(".createInRoot");
  const format = op.split(".")[1];
  const text = format === "text";
  const name = text ? "Proposal.txt" : "Proposal." + format;
  const bytes = text ? new TextEncoder().encode("Draft note") : createDocument(format, "Draft note");
  const mime = text ? "text/plain" : documentMime[format];
  const children = "files.drive.root.children.list";
  const producer = create ? driveRootGet.right.id : children;
  const required = new Set(["files.drives.list", children, ...change.requiresRights]);
  const sources = [...reads, ...officeReads, driveRootGet].filter(read => required.has(read.right.id));
  const state = setup(t, sources, [approvedChange(change)]);
  const { f, connect, preview } = state;
  let actor;
  // Deliberately present the same synthetic drive to independently authenticated
  // owners. Each provider response still has to match its requesting principal.
  f.graph = request => {
    const { pathname } = new URL(request.url);
    if (request.method !== "GET") throw Error("response lost");
    if (pathname === "/v1.0/me/drives") return Response.json({ value: [{ id: driveId, driveType: "business", name: "Work", owner: actor }] });
    if (pathname === "/v1.0/me/drive/root") return Response.json(root);
    if (pathname.endsWith("/contentStream")) return new Response(bytes, {
      status: text ? 206 : 200,
      headers: { "Content-Type": mime, ...(text && { "Content-Range": "bytes 0-" + (bytes.length - 1) + "/" + bytes.length }) },
    });
    const item = { id: "item-opaque", name, size: bytes.length, eTag: '"v1"', cTag: "before", file: { mimeType: mime },
      createdBy: actor, lastModifiedBy: actor, parentReference: { id: root.id, driveId, path: "/drives/b!drive/root:",
        siteId: root.sharepointIds.siteId }, sharepointIds: root.sharepointIds };
    return Response.json(pathname.endsWith("/root/children") ? { value: [item] } : item);
  };
  async function issue(owner) {
    actor = { user: { id: owner } };
    f.upstream.overrides = { oid: owner, sub: "synthetic-" + owner };
    const account = await connect([...required, op]);
    f.upstream.overrides = {};
    assert.equal(account.grant.identity.oid, owner);
    const drive = (await account.read("files.drives.list")).items[0].id;
    const ref = (await account.read(producer, { driveId: drive })).items[0].id;
    const request = { op, args: { driveId: drive, driveItemId: ref,
      ...(create ? { name, text: "Final note" } : { find: "Draft", replacement: "Final" }) } };
    const proposal = await account.propose(request);
    const page = async () => preview(await account.propose(request, proposal.intentId), { oid: owner });
    return { account, request, proposal, page, activate() { actor = { user: { id: owner } }; } };
  }
  return { ...state, issue };
}

for (const change of homeChanges) {
  test(change.right.id + " serializes distinct seals for the same drive across grants and owners", async t => {
    const { issue, f, row, calls, restart } = fixture(t, change);
    const first = await issue(oid);
    const same = await issue(oid);
    const different = await issue(other);
    const all = [first, same, different];
    assert.equal(new Set(all.map(x => x.account.grant.lineage)).size, 3);
    assert.equal(new Set(all.map(x => x.request.args.driveId)).size, 3);
    assert.equal(new Set(all.map(x => x.request.args.driveItemId)).size, 3);
    const target = digest(JSON.stringify(["files.drive", driveId]));
    const fence = digest(JSON.stringify(["m365:target:v1", null, target]));
    for (const { proposal } of all) assert.equal(row(proposal.intentId).mailbox, fence);
    const pages = await Promise.all(all.map(x => x.page()));
    const early = await Promise.all([same.page(), different.page()]);
    const checking = Promise.withResolvers();
    const releaseCheck = Promise.withResolvers();
    const started = Promise.withResolvers();
    const resume = Promise.withResolvers();
    const read = f.graph;
    first.activate();
    f.graph = async req => {
      if (req.method !== "PUT") {
        if (new URL(req.url).pathname === "/v1.0/me/drive/root") {
          checking.resolve();
          await releaseCheck.promise;
        }
        return read(req);
      }
      started.resolve();
      await resume.promise;
      throw Error("response lost");
    };
    const confirming = f.consent(pages[0]);
    await checking.promise;
    // The in-memory lock must stop another review before the durable claim exists.
    const preflightCount = calls.length;
    try {
      assert.equal(row(first.proposal.intentId).unresolved, 0);
      for (const page of early) assert.equal((await f.consent(page)).status, 400);
      assert.equal(calls.length, preflightCount);
    } finally {
      releaseCheck.resolve();
    }
    await started.promise;
    const before = calls.length;
    try {
      assert.equal(row(first.proposal.intentId).unresolved, 1);
      assert.equal((await f.consent(pages[1])).status, 400);
      assert.equal((await f.consent(pages[2])).status, 400);
      assert.equal(calls.length, before);
    } finally {
      resume.resolve();
    }
    assert.match(await (await confirming).text(), /Unknown/);
    restart();
    for (const peer of [same, different]) {
      assert.equal((await peer.account.status(first.proposal.intentId)).status, "Unavailable");
      const page = await peer.page();
      assert.match(await page.clone().text(), /required name="acknowledgment"/);
      assert.equal((await f.consent(page)).status, 400);
    }
    assert.equal((await first.account.propose(first.request, first.proposal.intentId)).status, "Unknown");
    assert.equal(row(first.proposal.intentId).unresolved, 1);
    assert.equal(calls.length, before);
    assert.equal(calls.filter(r => r.method === "PUT").length, 1);
  });

  for (const ancillary of change.requiresRights) {
    test(change.right.id + " loses " + ancillary + " after preflight and before claiming the PUT", async t => {
      const { issue, f, row, calls } = fixture(t, change);
      const { account, proposal, page } = await issue(oid);
      const ready = Promise.withResolvers();
      const resume = Promise.withResolvers();
      const confirm = f.options.approval.confirm;
      // Pause only the final dispatch. Preserve the broker's own recheck,
      // transaction, approval and provider dispatch implementations.
      t.mock.method(f.options.approval, "confirm", (ref, grant, ...rest) => {
        const dispatch = grant.dispatch;
        t.mock.method(grant, "dispatch", async (id, prepare, claim) => {
          if (claim) {
            ready.resolve(grant);
            await resume.promise;
          }
          return dispatch(id, prepare, claim);
        });
        return confirm(ref, grant, ...rest);
      });
      const before = calls.length;
      const confirming = f.consent(await page());
      const grant = await ready.promise;
      try {
        assert.equal(grant.lineage, account.grant.lineage);
        grant.recheck();
        assert.ok(calls.slice(before).some(r => new URL(r.url).pathname === "/v1.0/me/drive/root"));
        assert.ok(grant.rights.some(r => r.id === ancillary));
        assert.ok(grant.rights.some(r => r.id === change.right.id));
        // Change only the ancillary permission. The write stays in tenant
        // policy but is no longer reachable through the live grant.
        f.tenant.rights = f.tenant.rights.filter(id => id !== ancillary);
        f.restart();
        assert.ok(f.tenant.rights.includes(change.right.id));
        assert.throws(grant.recheck);
        assert.throws(account.grant.recheck);
      } finally {
        resume.resolve();
      }
      assert.equal((await confirming).status, 400);
      f.options.handle = async (_, live) => Response.json(live.rights.map(right => right.id));
      const remaining = await (await f.call(account.access)).json();
      assert.ok(remaining.includes("files.drives.list"));
      assert.ok(!remaining.includes(ancillary) && !remaining.includes(change.right.id));
      assert.equal(row(proposal.intentId).unresolved, 0);
      assert.equal(row(proposal.intentId).proposal, null);
      assert.ok(calls.every(r => r.method === "GET"));
    });
  }
}
