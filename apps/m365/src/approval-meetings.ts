import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

type Words = [en: string, es: string, ja: string];

const labels = new Map<string, Words>([
  ["Action", ["Action", "Acción", "操作"]],
  ["Subject", ["Subject", "Asunto", "件名"]],
  ["Time in UTC", ["Time in UTC", "Horario en UTC", "日時（UTC）"]],
  ["Calendar", ["Calendar", "Calendario", "予定表"]],
  ["Invitations", ["Invitations", "Invitaciones", "招待"]],
  ["Meeting", ["Meeting", "Reunión", "会議"]],
  ["Organizer", ["Organizer", "Organizador", "主催者"]],
  ["Concurrency", ["Concurrent edits", "Cambios simultáneos", "同時編集"]],
  ["allowRecording", ["Allow recording", "Permitir grabaciones", "録画を許可"]],
  ["allowTranscription", ["Allow transcription", "Permitir transcripciones", "文字起こしを許可"]],
  ["recordAutomatically", ["Record automatically", "Grabar automáticamente", "自動録画"]],
  ["allowedPresenters", ["Who can present", "Quién puede presentar", "発表できる人"]],
]);

const states = new Map<string, Words>([
  ["null", ["Unspecified", "Sin especificar", "未指定"]],
  ["true", ["Yes", "Sí", "はい"]],
  ["false", ["No", "No", "いいえ"]],
  ['"everyone"', ["Everyone", "Todos", "全員"]],
  ['"organization"', ["People in your organization", "Personas de tu organización", "組織内のユーザー"]],
  ['"organizer"', ["Organizer only", "Solo el organizador", "主催者のみ"]],
]);

export function meetingField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja", consequence: string) {
  const at = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  const name = labels.get(label);
  if (!name) throw new Error("Unreviewed meeting field");
  if (label === "Action") value = consequence;
  if (label === "Calendar" && value === "Not added to any calendar") value = [value, "No se añade a ningún calendario", "どの予定表にも追加しません"][at]!;
  if (label === "Invitations" && value === "None") value = [value, "Ninguna", "なし"][at]!;
  if (label === "Organizer" && value === "You") value = [value, "Tú", "自分"][at]!;
  if (label === "Concurrency") value = [value,
    "Se puede perder un cambio simultáneo después de la última comprobación. No hay una comprobación de versión atómica.",
    "最終確認後の同時編集が失われる場合があります。更新時にバージョンの一致は確認されません。"][at]!;
  if (["allowRecording", "allowTranscription", "recordAutomatically", "allowedPresenters"].includes(label)) {
    const pair = value.split(" → ");
    if (pair.length !== 2) throw new Error("Missing meeting option comparison");
    value = pair.map((key, i) => {
      const state = states.get(key);
      if (!state || (key === "null" ? i !== 0 : key.startsWith('"') !== (label === "allowedPresenters"))) {
        throw new Error("Unreviewed meeting option");
      }
      return state[at] + " (" + key + ")";
    }).join(" → ");
  }
  return { label: name[at], value };
}

export function meetingApproval(change: ChangeContract): ApprovedChange {
  const create = change.operation.op === "meetings.online.create";
  if (!create && change.operation.op !== "meetings.online.options") throw new Error("Unreviewed meeting action");
  return {
    change, scope: "personal", submitLabel: change.operation.label,
    translations: {
      es: {
        consequence: create
          ? "Se creará una reunión de Teams con el asunto y el horario UTC indicados. No se añadirá a ningún calendario ni se invitará a nadie. No se podrán consultar transcripciones después."
          : "Cambiarán las opciones indicadas de grabación, transcripción o presentación de una reunión que organizas. No se enviarán notificaciones.",
        changed: "Vuelve a comprobar la reunión antes de solicitar otra aprobación.",
        reconcile: (create ? "Comprueba en Teams si se creó la reunión." : "Comprueba las opciones de la reunión en Teams.") +
          " No repitas la operación mientras el resultado sea incierto.",
      },
      ja: {
        consequence: create
          ? "表示された件名と日時（UTC）で Teams 会議を作成します。予定表には追加されず、招待も送信されません。後から文字起こしを取得することはできません。"
          : "自分が主催する会議の録画、文字起こし、発表者について、表示された設定を変更します。通知は送信されません。",
        changed: "改めて承認を求める前に会議を確認してください。",
        reconcile: (create ? "Teams で会議が作成されたか確認してください。" : "Teams で会議の設定を確認してください。") +
          "結果が不明な間は再実行しないでください。",
      },
    },
  };
}
