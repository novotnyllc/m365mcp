import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string]>([
  ["Default calendar", ["Calendario predeterminado", "既定のカレンダー"]],
  ["Owner", ["Propietario", "所有者"]],
  ["Subject", ["Asunto", "件名"]],
  ["Time in UTC", ["Hora en UTC", "時刻（UTC）"]],
  ["Repeat", ["Repetición", "繰り返し"]],
  ["All dates in UTC", ["Todas las fechas en UTC", "すべての日付（UTC）"]],
  ["Invitations", ["Invitaciones", "招待"]],
  ["Required attendee", ["Asistente obligatorio", "必須出席者"]],
]);

export function calendarField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  if (locale === "en") return { label, value };
  const es = locale === "es";
  if (label === "Repeat") {
    const weekly = /^Weekly in UTC, ([2-9]|1[0-2]) occurrences including the first$/.exec(value);
    if (weekly) value = es ? `Cada semana en UTC, ${weekly[1]} veces en total, incluida la primera`
      : `毎週（UTC）、初回を含めて全 ${weekly[1]} 回`;
    else if (value === "Once") value = es ? "Una vez" : "1 回のみ";
  } else if (label === "Invitations") {
    if (value === "None") value = es ? "Ninguna" : "なし";
    else if (value === "Send to all required attendees. Distribution lists can reach additional people.") {
      value = es ? "Se enviarán a todos los asistentes obligatorios. Las listas de distribución pueden incluir a más personas."
        : "必須出席者全員に送信します。配布リストにより、他の人にも届く場合があります。";
    }
  }
  return { label: labels.get(label)?.[es ? 0 : 1] ?? label, value };
}

export function calendarApproval(change: ChangeContract): ApprovedChange {
  const { op, label } = change.operation;
  const invite = op === "calendar.invite";
  if (!invite && op !== "calendar.appointment") throw new Error("Unreviewed calendar action");
  return {
    change, scope: "personal", submitLabel: label,
    translations: {
      es: {
        consequence: invite ? "Se creará una reunión en tu calendario predeterminado y se enviarán invitaciones a todas las direcciones indicadas."
          : "Se agregará una cita a tu calendario predeterminado sin enviar invitaciones.",
        changed: "Revisa el calendario y el evento antes de solicitar otra aprobación.",
        reconcile: "Busca el evento y las invitaciones en Outlook. No repitas la acción si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: invite ? "既定のカレンダーに会議を作成し、表示されたすべてのアドレスに招待を送信します。"
          : "既定のカレンダーに個人の予定を追加します。招待は送信しません。",
        changed: "カレンダーと予定を確認してから、改めて承認を依頼してください。",
        reconcile: "Outlook で予定と招待を確認してください。結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
}
