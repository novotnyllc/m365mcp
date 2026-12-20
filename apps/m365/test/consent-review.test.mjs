import assert from "node:assert/strict";
import test from "node:test";
import { fixture as brokerFixture, issuer } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes, delegatedScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { release } from "../src/release-selection.ts";
import { acceptedSummary, choiceAssets, describeChoice, groupChoice, renderChoices, review, startSummary, subtitle } from "../src/consent.ts";
import { serverInfo } from "../src/mcp.ts";
import { programRight } from "../src/program-policy.ts";

const all = [...rights, programRight];

function fixture(t, policy = {}) {
  const f = brokerFixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, {
    name: serverInfo.title, subtitle, baseScopes, rights: all, audience: "https://graph.microsoft.com", renderChoices, choiceAssets, describeChoice, review, startSummary,
  });
  Object.assign(f.tenant, {
    rights: all.map(r => r.id), approved: delegatedScopes, reviewed: delegatedScopes, ...policy,
  });
  f.restart();
  return f;
}

for (const [reason, policy] of [
  ["ineligible", { rights: ["mail.send", "mail.programs"] }],
  ["pending", { approved: delegatedScopes.filter(scope => scope !== "Mail.Read") }],
]) {
  test(`a hidden JavaScript choice cannot be submitted when Read mail is ${reason}`, async t => {
    const f = fixture(t, policy);
    const page = await f.choices();
    const html = await page.clone().text();
    assert.ok(html.includes('value="mail.send"'));
    assert.ok(!html.includes('value="mail.programs"'));
    const forged = await f.consent(page, ["mail.send", "mail.programs"]);
    assert.equal(forged.status, 400);
    assert.equal(forged.headers.has("Location"), false);
    const { access_token } = await f.connect(["mail.send"]);
    const { eligible, rights } = await (await f.call(access_token)).json();
    assert.deepEqual(rights, ["mail.send"]);
    assert.ok(!Object.hasOwn(eligible, "mail.programs"));
  });
}

test("JavaScript alone stays a separate opt-in when Read mail is eligible", async t => {
  const f = fixture(t);
  const { access_token } = await f.connect(["mail.programs"]);
  const { eligible, rights } = await (await f.call(access_token)).json();
  assert.deepEqual(rights, ["mail.programs"]);
  assert.equal(eligible["mail.read"], "off");
});

const read = rights.find(r => r.id === "mail.read");
const send = rights.find(r => r.id === "mail.send");
const active = [read, programRight];
const dormant = [programRight];

test("every nonempty selection discloses profile sharing and only the access actually selected", () => {
  assert.equal(startSummary(null), serverInfo.description);
  for (const selection of [[read], [send], active, dormant, all]) {
    const { disclosure } = review(selection, [], null);
    assert.match(disclosure, /Codex and its model can see your results and account ID/);
    assert.match(disclosure, /ID stays the same after reconnecting/);
    assert.match(disclosure, /Tool descriptions automatically share your name, email and organization when available/);
    assert.equal(disclosure.includes("without asking again"), selection.includes(read));
    assert.equal(disclosure.includes("approve each change separately"), selection.includes(send));
  }
  assert.equal(review([], all, "en").disclosure, "");
  assert.equal(review([], [], "en").disclosure, "");
});

test("a retained JavaScript selection can change effective access in either direction", () => {
  assert.match(review(active, [], "en").changes[0], /programs can read your mail/);
  assert.match(review(dormant, [], "en").changes[0], /inactive/);
  assert.match(review(dormant, active, "en").changes[0], /stops JavaScript programs immediately.*turn back on/);
  assert.match(review(active, dormant, "en").changes[0], /also turns on.*clear Run JavaScript on mail/);
  assert.equal(review([read], dormant, "en").changes, undefined);
  assert.equal(review([read], active, "en").changes, undefined);
});

for (const [locale, profile, ongoing, approval, resumes, stops, delivery] of [
  ["es-MX,en;q=0.5", "comparten automáticamente", "sin volver a preguntar", "aprobación por separado", "activa también", "detiene de inmediato", "entrega"],
  ["ja-JP", "自動的に共有", "再確認せず", "毎回承認", "以前選択した", "直ちに停止", "配信は未確認"],
]) {
  test(`consent, profile, program changes and send outcome use ${locale}`, () => {
    const { disclosure, changes } = review(all, dormant, locale);
    assert.ok(disclosure.includes(profile) && disclosure.includes(ongoing) && disclosure.includes(approval));
    assert.ok(changes[0].includes(resumes));
    assert.ok(review(dormant, all, locale).changes[0].includes(stops));
    assert.ok(acceptedSummary(locale).includes(delivery));
    assert.notEqual(startSummary(locale), serverInfo.description);
    const html = renderChoices({}, all, { selected: [], pending: [], language: locale });
    assert.ok(html.includes('hidden data-requires="mail.read"'));
    assert.ok(!html.includes('data-off="Inactive"'));
    for (const right of all) {
      const { label, description } = describeChoice(right, locale);
      assert.notEqual(label, describeChoice(right, "en").label);
      assert.notEqual(description, describeChoice(right, "en").description);
      assert.ok(html.includes(label) && html.includes(description));
    }
  });
}

test("losing eligibility revokes the dependent choice even after Read mail becomes eligible again", async t => {
  const f = fixture(t);
  const { access_token } = await f.connect(["mail.read", "mail.programs", "mail.send"]);
  f.tenant.approved = delegatedScopes.filter(scope => scope !== "Mail.Read");
  f.restart();
  const reduced = await (await f.call(access_token)).json();
  assert.deepEqual(reduced.rights, ["mail.send"]);
  assert.ok(!Object.hasOwn(reduced.eligible, "mail.programs"));
  f.tenant.approved = delegatedScopes;
  f.restart();
  const restored = await (await f.call(access_token)).json();
  assert.deepEqual(restored.rights, ["mail.send"]);
  assert.equal(restored.eligible["mail.read"], "off");
  assert.equal(restored.eligible["mail.programs"], "off");
});

for (const [language, context] of [
  ["en-US", "For Microsoft 365"],
  ["es-MX", "Para Microsoft 365"],
  ["ja-JP", "Microsoft 365 向け"],
]) {
  test(`broker renders automatic sharing and effective program changes in ${language}`, async t => {
    const f = fixture(t);
    const headers = { "Accept-Language": language, Accept: "text/html" };
    assert.equal(subtitle(language), context);
    for (const [prior, selected] of [
      [[], [send]],
      [dormant, active],
      [active, dormant],
      [active, []],
    ]) {
      const previous = prior.length ? await f.connect(prior.map(r => r.id)) : undefined;
      const choices = await f.choices(previous?.access_token);
      const response = await f.consent(choices, selected.map(r => r.id), "allow", headers);
      assert.equal(response.status, 200);
      const html = await response.text();
      assert.ok(html.includes(`lang="${language.slice(0, 2)}"`));
      assert.ok(html.includes(`<small>${context}</small>`));
      const expected = review(selected, prior, language);
      if (selected.length) assert.ok(html.includes(expected.disclosure));
      else assert.ok(!html.includes(review([send], [], language).disclosure));
      for (const message of expected.changes ?? []) assert.ok(html.includes(message));
      for (const right of new Set([...prior, ...selected])) {
        const { label, description } = describeChoice(right, language);
        assert.ok(html.includes(label) && html.includes(description));
      }
    }
  });
}

for (const [locale, cue, effect] of [
  ["en", "Each action needs separate approval.", "Remove this task"],
  ["es", "La acción requiere aprobación aparte.", "Se eliminará la tarea"],
  ["ja", "実行には別途承認が必要です。", "全員のリストからタスクを削除します"],
]) {
  test(`removing permission to delete a task never reads as approving deletion in ${locale}`, async t => {
    const f = fixture(t);
    const ids = ["tasks.todo.lists", "tasks.todo.tasks", "tasks.todo.deleteTask"];
    const catalog = release.rights.filter(r => ids.includes(r.id));
    const scopes = [...baseScopes, "Tasks.Read", "Tasks.ReadWrite"];
    Object.assign(f.options, { rights: catalog, groupChoice });
    Object.assign(f.tenant, { rights: ids, reviewed: scopes, approved: scopes });
    f.restart();
    const headers = { "Accept-Language": locale, Accept: "text/html" };
    const picker = renderChoices({}, catalog, { language: locale, selected: [], pending: [] });
    assert.ok(picker.includes(cue) && picker.indexOf(cue) < picker.indexOf(effect));
    const { access_token } = await f.connect(ids);
    for (const keep of [ids.slice(0, 2), []]) {
      const page = await f.choices(access_token);
      const html = await (await f.consent(page, keep, "allow", headers)).text();
      const removed = html.match(/<section class="review-section" data-review="remove">([\s\S]*?)<\/section>/)?.[1];
      assert.ok(removed?.includes(cue) && removed.indexOf(cue) < removed.indexOf(effect));
    }
    for (const { change } of release.changes) {
      const right = release.rights.find(r => r.id === change.right.id);
      assert.ok(describeChoice(right, locale).description.startsWith(cue), right.id);
    }
  });
}

test("The operator client alone is named in localized consent, even with no display email", async t => {
  const f = fixture(t);
  for (const [language, profile] of [
    ["en", "Connection check can see your results and account ID"],
    ["es", "Connection check puede ver los resultados y el identificador de tu cuenta"],
    ["ja", "Connection check は、結果とアカウント ID"],
  ]) {
    const headers = { "Accept-Language": language };
    const start = await f.start({ client_id: issuer + "/clients/connection-check.json" });
    const login = await f.consent(start);
    const callback = f.callback(login);
    callback.headers.set("Accept-Language", language);
    const picker = await f.broker.fetch(callback);
    const review = await f.consent(picker, ["mail.read", "mail.send"], "allow", headers);
    const edited = await f.consent(review, [], "edit", headers);
    for (const page of [picker, review, edited]) {
      const html = await page.clone().text();
      assert.equal(page.status, 200);
      assert.ok(html.includes(profile));
      assert.doesNotMatch(html, /Codex|chatgpt\.com|its model|su modelo|そのモデル/);
    }
  }
});
