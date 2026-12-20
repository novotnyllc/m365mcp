import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import { inProgress } from "@m365mcp/graph/src/change-meetings.ts";
import type { ApprovedChange } from "./effects.ts";

type Words = [en: string, es: string, ja: string];

const labels = new Map<string, Words>([
  ["Action", ["Action", "Acción", "操作"]],
  ["Subject", ["Subject", "Asunto", "件名"]],
  ["Time in UTC", ["Time in UTC", "Horario en UTC", "日時（UTC）"]],
  ["Calendar", ["Calendar", "Calendario", "予定表"]],
  ["Invitations", ["Invitations", "Invitaciones", "招待"]],
  ["Other options", ["Other meeting options", "Otras opciones de la reunión", "その他の会議オプション"]],
  ["External ID", ["External ID", "ID externo", "外部 ID"]],
  ["If it exists", ["If it already exists", "Si ya existe", "既に存在する場合"]],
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

const during: Words = ["during a meeting in progress", "durante una reunión en curso", "開催中の会議"];
const applies = new Map<string, Words>([
  ["Applies", ["Applies", "Se aplica", "適用されます"]],
  ["Does not apply", ["Does not apply", "No se aplica", "適用されません"]],
]);

export function meetingField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja", consequence: string) {
  const at = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  const timing = /^(allowRecording|allowTranscription|recordAutomatically|allowedPresenters) in progress$/.exec(label)?.[1];
  if (timing) {
    // The wording must match the pinned in-progress column for that exact option.
    const option = labels.get(timing);
    const state = applies.get(value);
    if (!option || !state || (value === "Applies") !== inProgress[timing as keyof typeof inProgress]) {
      throw new Error("Unreviewed meeting timing");
    }
    return { label: at === 2 ? during[2] + "：" + option[2] : option[at] + " " + during[at], value: state[at] };
  }
  const name = labels.get(label);
  if (!name) throw new Error("Unreviewed meeting field");
  if (label === "Action") value = consequence;
  if (label === "Calendar" && value === "Not added to any calendar") value = [value, "No se añade a ningún calendario", "どの予定表にも追加しません"][at]!;
  if (label === "Other options" && value === "Not set by this request") value = [value, "Esta solicitud no las configura", "この要求では設定しません"][at]!;
  if (label === "If it exists" && value === "Your existing meeting with this external ID is returned unchanged") value = [value,
    "Se devuelve sin cambios tu reunión existente con este ID externo", "この外部 ID の既存の会議が変更されずに返されます"][at]!;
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
  const op = change.operation.op;
  const create = op === "meetings.online.create";
  const reuse = op === "meetings.online.createOrGet";
  if (!create && !reuse && op !== "meetings.online.options") throw new Error("Unreviewed meeting action");
  return {
    change, scope: "personal", submitLabel: change.operation.label,
    translations: {
      es: {
        consequence: create
          ? "Se creará una reunión de Teams con el asunto y el horario UTC indicados. No se añadirá a ningún calendario ni se invitará a nadie. No se podrán consultar transcripciones después."
          : reuse
          ? "Se creará una reunión de Teams independiente para el ID externo que elijas, o se devolverá sin cambios tu reunión existente con ese ID. No se añadirá a ningún calendario ni se invitará a nadie."
          : "Cambiarán las opciones indicadas de grabación, transcripción o presentación de una reunión que organizas. Quién puede presentar, la grabación y la transcripción también cambian en una reunión en curso; la grabación automática no. La documentación no indica si se notifica a los participantes.",
        changed: "Vuelve a comprobar la reunión antes de solicitar otra aprobación.",
        reconcile: (create || reuse ? "Comprueba en Teams si se creó la reunión." : "Comprueba las opciones de la reunión en Teams.") +
          " No repitas la operación mientras el resultado sea incierto.",
      },
      ja: {
        consequence: create
          ? "表示された件名と日時（UTC）で Teams 会議を作成します。予定表には追加されず、招待も送信されません。後から文字起こしを取得することはできません。"
          : reuse
          ? "指定した外部 ID で独立した Teams 会議を作成します。その ID の会議が既にある場合は、変更せずにその会議を返します。予定表には追加されず、招待も送信されません。"
          : "自分が主催する会議の録画、文字起こし、発表者について、表示された設定を変更します。発表者、録画、文字起こしの変更は開催中の会議にも適用されますが、自動録画は適用されません。参加者に通知されるかどうかはドキュメントに記載されていません。",
        changed: "改めて承認を求める前に会議を確認してください。",
        reconcile: (create || reuse ? "Teams で会議が作成されたか確認してください。" : "Teams で会議の設定を確認してください。") +
          "結果が不明な間は再実行しないでください。",
      },
    },
  };
}
