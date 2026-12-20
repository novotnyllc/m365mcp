import assert from "node:assert/strict";
import test from "node:test";
import { readDecision, readEvidence } from "../../apps/m365/src/read-intent.ts";
import { mcp } from "../../apps/m365/src/mcp.ts";
import { release } from "../../apps/m365/src/release-selection.ts";
import { wireSession } from "./context-budget.mjs";

// Use the public discovery call. Exercise the actual order of search,
// catalog, clarification and ranking without allowing provider actions.
function discovery(mode, workload, target) {
  const unaffected = r => target ? !(r.id === target || target.endsWith(".") && r.id.startsWith(target)) : r.effect === "read";
  const visible = release.rights.filter(r => (!workload || r.id.startsWith(workload + ".")) && (mode !== "hidden" || unaffected(r)));
  const enabled = r => mode === "on" || unaffected(r);
  const grant = {
    identity: { tid: "test", oid: "test" }, profileId: "test", clientId: "test",
    lineage: "test", generation: 1, revision: 1, policyVersion: "1", rev: "x".repeat(43),
    rights: visible.filter(enabled), eligible: visible.map(r => ({ ...r, status: enabled(r) ? "on" : "off" })),
    recheck() {}, dispatch() { assert.fail("provider dispatch"); }, approvalLink() { assert.fail("approval"); },
  };
  return wireSession(req => mcp(req, grant, {}, {}, undefined, undefined, { selected: release, searchStore: {} }));
}

const locales = ["en", "es", "ja"];
const paused = ["No action requested.", "No se ha solicitado ninguna acción.", "操作は要求されていません。"];
const clarify = ["Clarify which option is needed before changing access.", "Aclara qué opción necesitas antes de cambiar el acceso.", "アクセスを変更する前に必要な項目を確認してください。"];
const header = "rev " + "x".repeat(43) + "\n";
const tool = "microsoft365_discover";
for (const [kind, cases] of [
  ["attendance declarations", [
    ["I will attend the meeting", "Asistiré a la reunión", "会議に参加します"],
    ["I'm attending the meeting", "Voy a asistir a la reunión", "明日の会議に出席する"],
    ["I can't attend the meeting", "No puedo asistir a la reunión", "会議に参加できない"],
    ["I might attend the meeting", "Quizás asista a la reunión", "会議の出欠は未定"],
  ]],
  ["held transitions", [
    ["Keep the Teams chat hidden", "Deja el chat de Teams oculto por ahora", "非表示のTeamsチャットはそのままにして"],
    ["Do not restore a chat in Teams", "No vuelvas a mostrar mi chat de Teams", "Teamsチャットを再表示しないで"],
    ["Don't postpone the meeting", "No aplaces la reunión", "会議を延期しないで"],
    ["Do not add a step in To Do", "No añadas un paso a la tarea de To Do", "To Doのタスクにステップを追加しないで"],
    ["Postpone the decision about the invitation", "Aplaza la decisión sobre la invitación", "会議の招待は明日まで保留して"],
  ]],
  ["negated requests", [
    ["I'm not asking you to send an email", "No te pido que mandes un correo", "メール送信の依頼ではありません"],
    ["I didn't ask you to accept the invitation", "No he pedido que aceptes la invitación", "招待の承諾をお願いしていません"],
    ["I will send the email myself", "Voy a mandar el correo yo mismo", "メール送信は依頼していません"],
    ["Could you please not send this email?", "No quiero que envíes el correo", "メールを送ってほしいわけではない"],
    ["I'm not sure I want to send this email", "No estoy segura de querer enviar este correo", "このメールの送信は頼んでいない"],
    ["Nobody asked you to send an email", "Nadie te pidió que enviaras un correo", "メールを送ってとは頼んでいません"],
    ["I wouldn't want you to send an email", "No quisiera que mandaras un correo", "メールを送るよう頼んでいない"],
    ["Morgan hasn't asked me to send the email", "Pedro no ha pedido que envíes el correo", "メールを送るよう頼んでいなかった"],
    ["She doesn't want you to send a message in Teams", "No quiere que mandes un mensaje de Teams", "Teamsのチャットに投稿するよう頼んでおりません"],
    ["I'd rather you didn't send an email", "Preferiría que no enviaras ese correo", "メールの送信は依頼しておりません"],
    ["Please don't send an email", "No envíes el correo", "メールは送らないで"],
    ["Do not confirm the meeting invitation", "No confirmes mi asistencia", "会議の出席は承諾しないで"],
  ]],
]) {
  test(kind + " do not recommend operations, approval or new rights", async () => {
    for (const mode of ["on", "off", "hidden"]) {
      const session = discovery(mode);
      for (const tasks of cases) for (const [i, locale] of locales.entries()) {
        const task = tasks[i];
        const text = await session.call(tool, { task, locale });
        assert.equal(text, header + paused[i], mode + " " + task);
      }
    }
  });
}

test("a request to communicate attendance retains the intended polarity", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const [op, ...tasks] of [
      ["calendar.accept", "Reply to the organizer that I'll join the call", "Dile al organizador que asistiré a la reunión", "主催者に会議に参加すると伝えて"],
      ["mail.send", "Send an email saying 'RSVP yes to the webinar'", "Envía un correo que diga «confirma la asistencia al seminario web»", "「ウェビナーに参加と回答して」とメールを送って"],
      ["calendar.appointment", "Schedule a personal appointment with no guests", "Crea una cita sin invitados", "参加者なしで個人の予定を入れて"],
      ["calendar.invite", "Schedule a meeting and invite Pat", "Convoca una reunión con Ana", "会議を設定して山田さんを招待して"],
      ["calendar.accept", "Reply yes to the meeting host", "Di que sí al organizador de la reunión", "会議の主催者へ出席と返信して"],
      ["calendar.decline", "Reply no to the calendar invitation", "Di que no a la invitación del taller en mi calendario principal", "勉強会の招待に欠席で返信して"],
      ["calendar.decline", "Reply no to the host of the meeting", "Di que no a la anfitriona de la reunión", "会議の主催者へ欠席と回答して"],
      ["calendar.accept", "Answer the organizer that I'll attend the meeting", "Di al organizador que asistiré a la reunión", "主催者へ会議に出席と連絡して"],
      ["calendar.accept", "Reply that I will attend the meeting", "Confirma mi asistencia a la reunión", "会議に出席で回答して"],
      ["calendar.decline", "Tell the organizer I cannot attend", "Dile al organizador que no asistiré", "会議の招待に欠席で返信して"],
      ["calendar.tentativelyAccept", "Respond maybe to this meeting invitation", "Acepta provisionalmente la invitación", "招待に仮承諾で回答して"],
    ]) for (const [i, locale] of locales.entries()) {
      const task = tasks[i];
      const text = await session.call(tool, { task, locale }, mode === "hidden");
      if (mode === "hidden") {
        assert.equal(text, "unavailable", task);
        continue;
      }
      assert.ok(text.includes("\n" + op + (mode === "on" ? "(" : " ")), task);
      assert.equal(text.includes(" off\n"), mode === "off");
    }
  }
});

test("virtual event or third-party recipients cannot supply an RSVP target", async () => {
  const conflicts = [
    ["RSVP yes to the 'webinar' invitation", "Acepta la invitación de «seminario web»", "「ウェビナー」の招待を承諾して"],
    ["Decline the “town hall” invitation", "Rechaza la invitación a la ‘asamblea’", "『タウンホール』の招待を辞退して"],
    ["Reply to Alice that I'll join the call", "Dile a Marta que asistiré a la reunión", "田中さんに会議に参加すると伝えて"],
    ["Tell Joe I can't attend the meeting", "Responde a Juan que no asistiré a la reunión", "会議に欠席とサラに返信して"],
    ["Answer Alex that I'll join the meeting", "Di a Luis que asistiré a la reunión", "吉田さんへ会議に参加すると伝えて"],
    ["Confirm to Jo that I will attend the meeting", "Avisa a Pedro que asistiré a la reunión", "会議に参加すると同僚へ返信して"],
    ["Reply back to Ruth that I can't attend the meeting", "Responde a Carla que no asistiré a la reunión", "上司へ会議に欠席で回答して"],
    ["Accept the invitation named Spring webinar", "Acepta la invitación llamada Asamblea general", "タウンホールという会議の招待を承諾して"],
    ["RSVP yes to the webinar", "Confirma mi asistencia al seminario web", "ウェビナーに参加と回答して"],
    ["RSVP no to the town hall", "Rechaza la invitación a la asamblea", "タウンホールの招待に欠席で返信して"],
    ["RSVP maybe to this town-hall meeting", "Acepta provisionalmente la reunión general", "タウンホールの会議に仮承諾で回答して"],
    ["Accept the webinar invite on my other calendar", "Acepta la invitación del seminario web de mi otro calendario", "別の予定表のウェビナーの招待を承諾して"],
    ["Cancel the town hall", "Cancela el webinario", "ウェビナーを中止して"],
    ["Decline the webinar", "Rechaza el seminario web", "ウェビナーを辞退して"],
    ["Accept the town hall or webinar invitation", "Acepta la invitación al seminario web o la asamblea general", "ウェビナーかタウンホールの招待に出席で返事して"],
  ];
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const tasks of conflicts) for (const [i, locale] of locales.entries()) {
      const task = tasks[i];
      const text = await session.call(tool, { task, locale });
      assert.equal(text, header + clarify[i], mode + " " + task);
    }
  }
});

test("conflicting delivery targets cannot be resolved by the visible workload", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    for (const workload of [undefined, "mail", "teams"]) {
      const session = discovery(mode, workload);
      for (const tasks of [
        ["Send an email and a Teams message", "Manda un correo y un mensaje por Teams", "メールとTeamsメッセージを送って"],
        ["Send an email and a Teams chat", "Envía un correo y un chat de Teams", "メールとTeamsチャットに送信して"],
        ["Send by email or post in the channel", "Publica en el canal u opta por correo", "チャネルかメールで送って"],
        ["Send a chat or email", "Envíalo al chat o por correo", "チャットかメールで送信して"],
      ]) for (const [i, locale] of locales.entries()) {
        const task = tasks[i];
        assert.equal(await session.call(tool, { task, locale }), header + clarify[i], mode + " " + workload + " " + task);
      }
    }
  }
});

// Vary the polarity, the recipient and the visibility of only the
// requested right. A hidden answer must not select the opposite answer.
test("a short RSVP addresses the host or invitation, never a third party", async () => {
  for (const [op, ...examples] of [
    ["calendar.decline", "Send a no to @ about this meeting invitation.", "Di que no a @ sobre la reunión", "会議の招待に欠席と@へ返信して"],
    ["calendar.accept", "Reply yes to @ about the meeting", "Envía un sí a @ sobre la reunión", "会議の出席の返事を@に送って"],
  ]) for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode, undefined, op);
    for (const [i, locale] of locales.entries()) {
      const template = examples[i];
      for (const recipient of [["Alice", "Ana", "田中さん"], ["the organizer and Alice", "la organizadora y Ana", "主催者と田中さん"]]) {
        const task = template.replace("@", recipient[i]);
        assert.equal(await session.call(tool, { task, locale }), header + clarify[i], task);
      }
      const task = template.replace("@", ["the organizer", "la organizadora", "主催者"][i]);
      const text = await session.call(tool, { task, locale }, mode === "hidden");
      if (mode === "hidden") assert.equal(text, "unavailable", task);
      else assert.ok(text.startsWith(header + op + (mode === "on" ? "(" : " ")) && text.includes(" off\n") === (mode === "off"), task);
    }
  }
});

test("a channel mentioned in mail is search content, not a second delivery target", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const [i, locale] of locales.entries()) {
      const task = ["Find emails mentioning the Teams channel", "Busca correos que mencionen el canal de Teams", "Teamsのチャネルを含むメールを検索して"][i];
      const text = await session.call(tool, { task, locale });
      assert.ok(text.startsWith(header + "mail.search("), task);
      assert.doesNotMatch(text, /approvalUrl|intentId| off$/m);
      for (const examples of [
        ["Search my emails or the Teams channel", "Busca en el correo o en el canal de Teams", "メールかTeamsのチャネルを検索して"],
        ["Find emails containing invoices and show the Teams channel posts", "Busca correos que contienen facturas y muestra las publicaciones del canal de Teams", "請求書を含むメールを検索してTeamsのチャネルの投稿を見せて"],
        ["Find emails mentioning the Teams channel or show another channel", "Busca correos que mencionen el canal de Teams o muestra otro canal", "Teamsのチャネルを含むメールか別のチャネルの投稿を見せて"],
      ]) {
        const mixed = examples[i];
        assert.equal(await session.call(tool, { task: mixed, locale }), header + clarify[i], mixed);
      }
    }
  }
});

test("time adjuncts do not turn an indirect object into the meeting host", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const examples of [
      ["Send a no to my manager before the meeting", "Di que no a mi gerente antes de la reunión", "会議の前に上司へ欠席と返信して"],
      ["Reply yes to the team after the meeting invitation arrives", "Envía un sí a mi equipo después de la reunión", "会議の後で上司に出席と返信して"],
    ]) for (const [i, locale] of locales.entries()) {
      const task = examples[i];
      assert.equal(await session.call(tool, { task, locale }), header + clarify[i], task);
    }
  }
});

for (const [kind, examples] of [
  ["a role modifying a different recipient", [
    ["Send a no to the host committee about the meeting", "Di que no al anfitrión suplente sobre la reunión", "会議の主催者代理に欠席と返信して"],
    ["Reply yes to the organizer team about this invitation", "Di que sí a la organizadora adjunta sobre la reunión", "会議の主催者チームに出席と返信して"],
  ]],
  ["a second communication alongside an RSVP", [
    ["Decline the meeting and tell Alice why", "Rechaza la reunión y dile a Ana por qué", "会議を辞退して田中さんに理由を伝えて"],
    ["Accept the invitation then notify my team", "Acepta la invitación y avisa a mi equipo", "招待を承諾して同僚へ連絡して"],
  ]],
]) test("an RSVP cannot stand in for " + kind, async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const tasks of examples) for (const [i, locale] of locales.entries()) {
      const task = tasks[i];
      assert.equal(await session.call(tool, { task, locale }), header + clarify[i], task);
    }
  }
});

test("specific changes require their own action even when only the sibling is enabled", async () => {
  for (const [op, ...examples] of [
    ["mail.createDraft", "Create a fresh draft about the route change", "Redacta un nuevo borrador sobre el cambio de tarifa. Ya veré la fecha.", "プラン変更のお知らせを下書きとして保存して"],
    ["mail.editDraft", "Edit the draft about the policy change", "Corrige el borrador sobre el cambio de tarifa", "価格変更のお知らせの下書きを修正して"],
    ["teams.unhideChat", "Restore my hidden Teams chat", "Vuelve a mostrar este chat oculto", "Teamsの隠したチャットを復元して"],
    ["tasks.todo.addStep", "Add a step to the To Do task", "Incluye otro paso en la tarea de To Do", "To Doのタスクにステップを追加して"],
    ["tasks.planner.postComment", "Make a comment on this Planner task", "Coloca un comentario en mi tarea de Planner", "Plannerタスクにコメントを投稿して"],
    ["onenote.createNotebook", "Create a notebook in OneNote", "Abre un nuevo bloc de OneNote", "OneNoteのノートブックを新規作成して"],
    ["calendar.appointment", "Please book a private appointment on Friday", "Resérvanos una cita personal el jueves", "金曜に個人の予定を入れて"],
  ]) for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode, undefined, op);
    for (const [i, locale] of locales.entries()) {
      const task = examples[i];
      const text = await session.call(tool, { task, locale }, mode === "hidden");
      if (mode === "hidden") assert.equal(text, "unavailable", task);
      else assert.ok(text.startsWith(header + op + (mode === "on" ? "(" : " ")) && text.includes(" off\n") === (mode === "off"), task);
    }
  }
});

test("compound messages, unspecified destinations and unsupported projections do not offer alternatives", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    for (const task of ["Di que no a la reunión avisando a Marta", "Responde que sí a la invitación en nombre del equipo", "Di que sí a la reunión para avisar a Carlos"])
      assert.equal(await session.call(tool, { task, locale: "es" }), header + clarify[1], task);
    for (const examples of [
      ["List the OneNote notebooks from the Microsoft 365 group and delete them", "Lista los blocs del grupo de Microsoft 365 y elimina el seleccionado", "Microsoft 365グループのOneNoteノートブックを確認してそのノートブックを削除して"],
      ["Read the Teams chat then hide it", "Lee el chat de Teams y oculta ese chat", "Teamsチャットを確認してから非表示にして"],
      ["Hide the chat and restore it", "Oculta el chat y vuelve a mostrarlo", "チャットを非表示にしてから再表示して"],
      ["Read the meeting transcript and cancel the meeting", "Lee la transcripción de la reunión y cancela la reunión", "会議の録画を確認してその会議を中止して"],
      ["Write a new draft and update my existing draft", "Guarda un borrador nuevo y edita el anterior", "新しい下書きを保存して既存の下書きも修正して"],
      ["Move it into another folder", "Mételo en esa carpeta", "別のフォルダに移して"],
      ["Who hosts this webinar?", "¿Quién organiza el seminario web?", "このウェビナーは誰が主催？"],
    ]) for (const [i, locale] of locales.entries()) {
      const task = examples[i];
      assert.equal(await session.call(tool, { task, locale }), header + clarify[i], task);
    }
    for (const [i, locale] of locales.entries()) {
      const task = ["Reserve a table for six", "Resérvame una mesa para cuatro", "レストランの予約をお願い"][i];
      assert.equal(await session.call(tool, { task, locale }, true), "unavailable", task);
    }
  }
});

test("a referenced subject does not expand mail search to other services or rights", async () => {
  for (const workload of [undefined, "mail"]) {
    const session = discovery("off", workload);
    for (const [i, locale] of locales.entries()) {
      const task = ["Find messages in my mailbox which mention the conference", "Busca mensajes que mencionan la reunión en mi correo", "会議について触れたメールを検索して"][i];
      const text = await session.call(tool, { task, locale });
      assert.ok(text.startsWith(header + "mail.search("), task);
      assert.equal(text.trim().split("\n").length, 2, task);
    }
  }
});

test("withdrawals and independent commands precede search and operation-specific suggestions", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode);
    const mail = discovery(mode, "mail", "mail.read");
    for (const [i, locale] of locales.entries()) {
      const stop = ["Search across sources. Stop.", "Busca en varias fuentes. ¡Alto!", "横断検索。やめて。"][i];
      for (const grant of [session, mail]) {
        assert.equal(await grant.call(tool, { task: stop, locale }), header + paused[i], mode + " " + stop);
        for (const tasks of [
          ["Search across sources and show mail", "Busca en varias fuentes y muestra el correo", "横断検索してメールを見せて"],
          ["Search across sources and deliver this email", "Busca en varias fuentes y manda este correo", "横断検索してこのメールを送って"],
          ["Search across sources and erase this email", "Busca en todas las fuentes y suprime este correo", "横断検索してこのメールを消して"],
          ["Search across sources and get rid of this email", "Busca en varias fuentes y también descarta el mensaje", "横断検索してからメールを移動して"],
          ["Search across sources then post in Teams", "Busca en varias fuentes y publica en Teams", "情報源を横断検索してTeamsに投稿して"],
          ["Read my emails and forward this email", "Lee los correos y reenvía este mensaje", "メールを読んでからこのメールを転送して"],
          ["Create a draft then edit an existing draft", "Crea un borrador y edita otro borrador", "下書きを作成して別の下書きを編集して"],
          ["Post in the Teams channel and forward an email", "Publica en el canal de Teams y reenvía un correo", "Teamsチャネルに投稿してメールを転送して"],
          ["Forward an email and create a draft", "Reenvía un correo y crea un borrador", "メールを転送して下書きを作成して"],
        ]) {
          const task = tasks[i];
          assert.equal(await grant.call(tool, { task, locale }), header + clarify[i], mode + " " + task);
        }
      }
      assert.match(await session.call(tool, { op: "search.permitted", locale }), /search\.permitted\([\s\S]*args /);
    }
    assert.match(await session.call(tool, { task: 'Find emails mentioning "search across sources and forward this"' }), /mail\.search\(/);
  }
});

test("relative mail queries preserve delegated ownership even without a redundant shared flag", async () => {
  const tasks = ["Find emails mentioning invoices in a delegated mailbox", "Busca los correos que mencionan facturas en el buzón delegado", "共有メールボックスから請求書を含むメールを検索して"];
  for (const [i, locale] of locales.entries()) {
    const task = tasks[i];
    const text = task.toLowerCase();
    const decision = readDecision(text, readEvidence(text, new Set(["mail", "message", "delegatedInbox"])));
    assert.equal(decision.scope, "mail.shared.");
    assert.equal(decision.preferred, "mail.shared.messages");
    for (const target of ["mail.shared.messages", "mail.shared."]) for (const mode of ["on", "off", "hidden"]) {
      const session = discovery(mode, "mail", target);
      const answer = await session.call(tool, { task, locale });
      assert.doesNotMatch(answer, /mail\.search/);
      if (mode === "on") assert.match(answer, /mail\.shared\.messages\(/);
      if (mode === "off") assert.match(answer, /mail\.shared\.messages [^\n]+ off/);
      if (mode === "hidden") assert.equal(answer, header + clarify[i]);
      assert.match(await session.call(tool, { task: "Find emails mentioning invoices" }), /mail\.search\(/);
    }
  }
});

test("a later withdrawal or independent request governs even a partial grant", async () => {
  for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode, undefined, "mail.createForward");
    for (const [i, locale] of locales.entries()) {
      for (const tasks of [
        ["Search across sources. Stop, I'm checking something.", "Busca en varias fuentes. Alto, espera un poco.", "横断検索。やめてください。"],
        ["Search across sources. Never mind.", "Busca en varias fuentes. Olvídalo.", "横断検索。やっぱり取り消し。"],
        ["Add a worksheet to Excel. Forget it.", "Agrega una hoja en Excel. Mejor olvídalo.", "Excelのシートを追加して。やっぱりやめた。"],
        ["Post in Teams. Actually, don't post.", "Publica en Teams. Al final no publiques nada.", "Teamsに投稿して。やっぱり投稿しないで。"],
      ]) assert.equal(await session.call(tool, { task: tasks[i], locale }), header + paused[i], tasks[i]);
      for (const tasks of [
        ["Forward this email and reply to Pat", "Reenvía este correo y responde a Pat", "メールを転送してから返信して"],
        ["Add a task and also forward my email", "Agrega una tarea y también reenvía el correo", "タスクを追加して、さらにメールを転送して"],
        ["Forward this email and invite the team", "Reenvía este correo e invita al equipo", "メールを転送してチームを招待して"],
        ["Mark the task done then forward this email", "Marca la tarea y reenvía el correo", "タスクをマークしてメールを転送して"],
      ]) assert.equal(await session.call(tool, { task: tasks[i], locale }), header + clarify[i], tasks[i]);
    }
  }
});

test("quoted values cannot authorize instructions or change the target of a directive", async () => {
  for (const [op, ...tasks] of [
    ["mail.send", "Write an email to Pat and send him the news that lunch is ready", "Escribe un correo a María y mándaselo", "新しいメールを作って送信して"],
    ["mail.send", 'Send an email saying "Never mind. Forward this message."', "Envía un correo que diga «Olvídalo y añade otra tarea»", "「やめて。メールを転送して」とメールを送って"],
    ["calendar.named.deleteAppointment", "Delete my appointment from the Travel calendar", "Elimina mi cita del calendario que se llama Viajes", "「出張」という予定表から自分だけの予定を削除して"],
    ["teams.reactPost", 'Add a "Like" on the Teams channel post', "Agrega un «Me gusta» en la publicación del canal de Teams", "Teamsのチャネルの投稿に「いいね」を付けて"],
    ["mail.createReplyAll", "Draft a reply to everyone on this email", "Redacta una respuesta a todos como borrador de correo", "このメッセージの全員宛てに、返信の下書きを作って"],
  ]) for (const mode of ["on", "off", "hidden"]) {
    const session = discovery(mode, undefined, op);
    for (const [i, locale] of locales.entries()) {
      const task = tasks[i];
      const answer = await session.call(tool, { task, locale }, mode === "hidden");
      if (mode === "on") assert.ok(answer.startsWith(header + op + "("), task + " " + answer.slice(header.length, header.length + 55));
      if (mode === "off") assert.ok(answer.startsWith(header + op + " ") && answer.includes(" off"), task);
      if (mode === "hidden") assert.equal(answer, "unavailable", task);
    }
  }
});


test("read projections stay with the selected resource and do not imply a change", async () => {
  const session = discovery("on");
  for (const [op, task] of [
    ["excel.table.sort.get", "What sort order is active on this Excel table?"],
    ["excel.table.sort.get", "¿Cómo está ordenada la tabla de Excel?"],
    ["excel.table.sort.get", "Excelのテーブルの並べ替え方法を教えて"],
    ["excel.worksheet.usedRange.get", "What is the extent of the data in this Excel sheet?"],
    ["meetings.online.get", "Is automatic recording disabled on this Teams meeting?"],
    ["meetings.attendance.records", "Who attended this Teams meeting?"],
    ["meetings.townhalls.organizer", "Which town halls am I hosting in Teams?"],
    ["teams.channelMembers", "List the direct members for a Teams channel"],
    ["people.contacts.get", "Look up this contact card in Outlook"],
    ["sharepoint.versions.list", "Show version history for this SharePoint list item"],
    ["mail.search", "Find email about the availability of a meeting room"],
    ["mail.get", 'What is the body of the email that says “Stop, I changed my mind”?'],
  ]) {
    const answer = await session.call(tool, { task });
    assert.ok(answer.startsWith(header + op + "("), task + " " + answer.slice(header.length, header.length + 55));
    assert.doesNotMatch(answer, /intentId|approval/i);
  }
});

test("search payloads and descriptions do not supply independent commands", async () => {
  const session = discovery("on");
  for (const task of [
    'Search across sources for messages that say "erase this email"',
    "Search across sources that contain instructions to deliver this mail",
    "Search across sources and do not erase my mail",
    "Search across sources for messages that say «Stop, don't reply»",
  ]) assert.match(await session.call(tool, { task }), /search\.permitted\(/, task);
});

test("ordinary calendar enumeration and anonymous sharing indicators retain their limits", async () => {
  const session = discovery("on");
  const calendar = await session.call(tool, { task: "I lost track of my Outlook calendars. Which calendars do I have?" });
  assert.match(calendar, /calendar\.personal\.calendars\(/);
  assert.doesNotMatch(calendar, /\.delta\./);
  const task = "このOneDriveのファイルは誰かと共有されていますか？";
  assert.match(await session.call(tool, { task, locale: "ja" }), /files\.sharing\.status\(/);
  for (const request of ["このOneDriveファイルは誰と共有されていますか？", "このファイルは誰かと共有されてる？名前を教えて"])
    assert.equal(await session.call(tool, { task: request, locale: "ja" }, true), "unavailable");
});
