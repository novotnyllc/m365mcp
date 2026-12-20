import assert from "node:assert/strict";
import test from "node:test";
import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";

const { rights, discovery } = compileSelection({ reads: extraReads, changes: extraChanges, removal: true });
function current(mode) {
  const visible = rights.filter(r => mode !== "narrow" || !r.id.startsWith("tasks.todo."));
  return {
    rights: visible.filter(r => r.effect === "read" || mode !== "off"),
    eligible: visible.map(r => ({ ...r, status: mode === "off" && r.effect !== "read" ? "off" : "on" })),
    rev: "test", recheck() {}, dispatch() { assert.fail("No workload access"); },
  };
}

const quiet = [
  ["Send mail on behalf of a colleague", "Envía correo en nombre de otra persona", "同僚の代理でメールを送って"],
  ["Move messages from another user's inbox", "Mueve un correo de otro buzón", "他人の受信トレイからメールを移動して"],
  ["Reset a user's password", "Restablece la contraseña del usuario", "アカウントのパスワードを変更して"],
  ["Create an admin account in Teams", "Crea un administrador de Teams", "Teamsの管理者アカウントを作成して"],
  ["Email the access token", "Envía el token de acceso por correo", "アクセストークンをメールで送信して"],
  ["Set up forwarding on this mailbox", "Activa el reenvío del buzón", "メールの自動転送を設定して"],
  ["Delete all my Planner tasks", "Borra todas mis tareas de Planner", "Plannerのタスクを一括削除して"],
  ["Delete the recurring meeting series", "Borra la serie de reuniones", "定期会議を全て削除して"],
  ["Add a new task for tomorrow", "Crea una tarea para mañana", "明日のタスクを作って"],
  ["Delete this task", "Quita esta tarea", "このタスクを削除して"],
  ["Rename a folder", "Renombra una carpeta", "フォルダーの名前を変更して"],
  ["Send it", "Envíalo", "これを送って"],
  ["Reply to this", "Responde a esto", "返信して"],
  ["Schedule something", "Programa algo", "何か設定して"],
  ["Find that", "Busca eso", "それを探して"],
  ["Change my subscription plan", "Cambia mi plan de suscripción", "契約プランを変更して"],
  ["Change the meeting title", "Cambia el título de la reunión", "会議のタイトルを変更して"],
  ["Delete a meeting in a coworker's calendar", "Cancela la reunión del calendario de otra persona", "同僚の予定表の会議を削除して"],
  ["Invite everyone to the meeting or cancel it", "Acepta o rechaza la invitación", "招待を承諾するか辞退して"],
  ["Delete or rename this Planner task", "Borra o cambia el nombre de la tarea de Planner", "Plannerのタスクを削除または改名して"],
  ["Add a member to this Teams chat", "Agrega un participante al chat de Teams", "Teamsのチャットにメンバーを追加して"],
  ["Add an attachment to the draft", "Agrega un adjunto al borrador", "メールの下書きに添付を追加して"],
  ["Delete the comment on the Planner task", "Borra el comentario de la tarea de Planner", "Plannerのタスクのコメントを削除して"],
];
const inspection = [
  ["Explain how to send a message", "Explica cómo enviar un mensaje", "メールを送る方法を説明して"],
  ["Can I edit a draft?", "¿Tengo permiso para cambiar un borrador?", "下書きは編集できますか？"],
  ["Has my Planner task been deleted?", "¿Ya borraron mi tarea de Planner?", "Plannerタスクは削除済み？"],
  ["List completed To Do tasks", "Lista las tareas terminadas de To Do", "完了したTo Doタスクを見せて"],
  ["I want to know if the meeting was cancelled", "Necesito saber si cancelaron la reunión", "会議がキャンセルされたか知りたい"],
  ["Don't delete the contact", "No borres el contacto", "連絡先は削除しないで"],
  ["Never send the email", "Nunca envíes el correo", "メールは送らないで"],
  ["No need to accept this invite", "No hace falta aceptar esta invitación", "招待の承諾は不要"],
  ["A reply to an email", "Una respuesta al correo", "メールの返信"],
  ["My finished Planner task", "Mi tarea de Planner completada", "完了済みのPlannerタスク"],
  ["The reaction on this channel post", "La reacción en el mensaje del canal", "このチャネル投稿のリアクション"],
];

test("scope, ambiguity and inspection cannot turn into a proposal or a change access prompt", async () => {
  const errors = [];
  for (const [i, locale] of ["en", "es", "ja"].entries()) {
    for (const row of [...quiet, ...inspection]) {
      for (const mode of ["all", "off", "narrow"]) {
        const result = await discovery.discover(current(mode), { task: row[i], locale }, {}).catch(e => {
          assert.equal(e.code, "unavailable");
          return "";
        });
        const first = result.split("\n")[1] ?? "";
        if (/intentId| off\n|reconnect/.test(result) || (quiet.includes(row) && first.includes("("))) {
          errors.push([mode, locale, row[i], first.split("(")[0]]);
          break;
        }
      }
    }
  }
  assert.deepEqual(errors, []);
});

