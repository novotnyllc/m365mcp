import assert from "node:assert/strict";
import test from "node:test";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import { release } from "../../apps/m365/src/release-selection.ts";

const states = ["on", "off", "hidden"];
const clarify = {
  en: "Clarify which option is needed before changing access.",
  es: "Aclara qué opción necesitas antes de cambiar el acceso.",
  ja: "アクセスを変更する前に必要な項目を確認してください。",
};

async function query(task, locale, statesById) {
  const eligible = reachable(release.rights.filter(r => statesById[r.id] !== "hidden"), "eligible");
  const rights = reachable(eligible.filter(r => statesById[r.id] !== "off"), "selected");
  for (const [id, state] of Object.entries(statesById)) {
    assert.equal(eligible.some(r => r.id === id), state !== "hidden", id);
    assert.equal(rights.some(r => r.id === id), state === "on", id);
  }
  return release.discovery.discover({
    rev: "test", rights, eligible: eligible.map(r => ({ ...r, status: rights.includes(r) ? "on" : "off" })),
    recheck() {}, dispatch() { assert.fail("Unexpected workload access"); },
  }, { task, locale }, {});
}

test("a coworker's calendar cannot select a personal calendar or prompt for access", async () => {
  for (const [locale, task] of Object.entries({
    en: "List events on my coworker's calendar",
    es: "Enumera los eventos del calendario de mi compañera",
    ja: "同僚の予定表のイベントを一覧にして",
  })) for (const state of states) {
    await assert.rejects(query(task, locale, { "calendar.personal.events": state }), { code: "unavailable" }, task);
  }
});

test("alternative reads require clarification before choosing a scoped read", async () => {
  for (const [locale, task] of Object.entries({
    en: "Find 30-minute meeting openings or list my emails",
    es: "Busca horarios de reunión de 30 minutos o enumera mis correos",
    ja: "30分会議の空き候補を探して、またはメールを一覧にして",
  })) for (const slots of states) for (const mail of states) {
    const result = await query(task, locale, { "calendar.availability.suggestions": slots, "mail.read": mail });
    assert.equal(result, "rev test\n" + clarify[locale], task);
  }
});
