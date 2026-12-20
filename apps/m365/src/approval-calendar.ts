import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string]>([
  ["Calendar ID", ["Id. del calendario", "カレンダー ID"]],
  ["Action", ["Acción", "操作"]],
  ["Event ID", ["Id. del evento", "予定 ID"]],
  ["Scope", ["Alcance", "対象範囲"]],
  ["Original start", ["Inicio original", "元の開始日時"]],
  ["Reminder time in UTC", ["Hora del recordatorio en UTC", "リマインダーの時刻（UTC）"]],
  ["New reminder time in UTC", ["Nueva hora del recordatorio en UTC", "変更後のリマインダーの時刻（UTC）"]],
  ["Reminder check", ["Comprobación del recordatorio", "リマインダーの確認"]],
  ["Current time in UTC", ["Hora actual en UTC", "現在の日時（UTC）"]],
  ["New time in UTC", ["Nueva hora en UTC", "変更後の日時（UTC）"]],
  ["Location", ["Lugar", "場所"]],
  ["Organizer", ["Organizador", "主催者"]],
  ["Your role", ["Tu función", "自分の役割"]],
  ["Current response", ["Respuesta actual", "現在の回答"]],
  ["Current attendee (required)", ["Asistente actual (obligatorio)", "現在の必須出席者"]],
  ["Current attendee (optional)", ["Asistente actual (opcional)", "現在の任意出席者"]],
  ["Current attendee (resource)", ["Recurso actual", "現在のリソース"]],
  ["After approval", ["Tras la aprobación", "承認後"]],
  ["Notices", ["Avisos", "通知"]],
  ["Notify", ["Notificar a", "通知先"]],
  ["Version check", ["Control de versión", "バージョン確認"]],
  ["Other calendar", ["Otro calendario propio", "自分の他の予定表"]],
  ["Default calendar", ["Calendario predeterminado", "既定のカレンダー"]],
  ["Owner", ["Propietario", "所有者"]],
  ["Subject", ["Asunto", "件名"]],
  ["Time in UTC", ["Hora en UTC", "時刻（UTC）"]],
  ["Repeat", ["Repetición", "繰り返し"]],
  ["All dates in UTC", ["Todas las fechas en UTC", "すべての日付（UTC）"]],
  ["Invitations", ["Invitaciones", "招待"]],
  ["Required attendee", ["Asistente obligatorio", "必須出席者"]],
]);

const notices = new Map<string, [string, string]>([
  ["Scope:Single event", ["Un solo evento", "単発の予定"]],
  ["Your role:Attendee", ["Asistente", "出席者"]],
  ["Your role:Organizer", ["Organizador", "主催者"]],
  ["Current response:organizer", ["Organizador", "主催者"]],
  ["Current response:notResponded", ["Sin responder", "未回答"]],
  ["Current response:tentativelyAccepted", ["Aceptada provisionalmente", "仮承諾"]],
  ["Current response:accepted", ["Aceptada", "承諾済み"]],
  ["Current response:declined", ["Rechazada", "辞退済み"]],
  ["After approval:Same attendees at the new time.", ["Los mismos asistentes a la nueva hora.", "出席者はそのままで日時を変更します。"]],
  ["After approval:Your response changes. The attendee list is unchanged.", ["Cambiará tu respuesta. Se mantendrá la lista de asistentes.", "自分の回答を変更します。出席者は変わりません。"]],
  ["After approval:Cancel this meeting and move it to Deleted Items.", ["Se cancelará la reunión y se moverá a Elementos eliminados.", "会議をキャンセルして削除済みアイテムに移動します。"]],
  ["After approval:Remove this appointment.", ["Se eliminará esta cita.", "この予定を削除します。"]],
  ["Reminder check:The scheduled time has passed. Outlook does not confirm whether a notification appeared.",
    ["Ya pasó la hora programada. Outlook no confirma si apareció la notificación.", "設定時刻を過ぎています。通知が表示されたかどうかは Outlook で確認できません。"]],
  ["Notices:None", ["Ninguno", "なし"]],
  ["Notices:Send your response to the organizer.", ["Se enviará tu respuesta al organizador.", "主催者に回答を送信します。"]],
  ["Notices:Send cancellation to every attendee. Lists may reach additional people.",
    ["Se avisará de la cancelación a todos los asistentes. Las listas pueden incluir a más personas.", "出席者全員にキャンセル通知を送信します。配布リストにより、他の人にも届く場合があります。"]],
  ["Notices:Send the time update to every attendee. Lists may reach additional people.",
    ["Se enviará la nueva hora a todos los asistentes. Las listas pueden incluir a más personas.", "出席者全員に日時変更を通知します。配布リストにより、他の人にも届く場合があります。"]],
  ["Version check:Outlook may change after the final check. The service may ignore a conditional request.",
    ["La cita o reunión puede cambiar tras la última comprobación. Outlook podría ignorar la condición de versión.", "最終確認後に予定が変わる場合があります。Outlook がバージョン条件を無視する可能性があります。"]],
]);

export function calendarField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja", consequence: string) {
  if (locale === "en") return { label, value };
  const es = locale === "es";
  value = notices.get(label + ":" + value)?.[es ? 0 : 1] ?? value;
  if (label === "Action") value = consequence;
  if (label === "Scope") {
    const series = /^Only this (occurrence|exception) in series (.+)$/.exec(value);
    if (series) {
      const exception = series[1] === "exception";
      value = es ? (exception ? "Solo esta excepción de la serie " : "Solo esta instancia de la serie ") + series[2]
        : "シリーズ " + series[2] + (exception ? " の変更済みのこの回のみ" : " のこの回のみ");
    }
  } else if (label === "Repeat") {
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

const create: [string, string] = ["Busca el evento y las invitaciones en Outlook.", "Outlook で予定と招待を確認してください。"];
const move: [string, string] = ["Comprueba la hora del evento y los avisos de cambio en Outlook.", "Outlook で予定の日時と変更通知を確認してください。"];
const remove: [string, string] = ["Comprueba el calendario, Elementos eliminados y los avisos de cancelación en Outlook.", "Outlook でカレンダー、削除済みアイテム、キャンセル通知を確認してください。"];
const reply: [string, string] = ["Comprueba tu respuesta y los elementos enviados en Outlook.", "Outlook で回答と送信済みアイテムを確認してください。"];
const reminder: [string, string] = ["Comprueba este recordatorio en Outlook.", "Outlook でこのリマインダーを確認してください。"];
const actions = new Map<string, [string, string, [string, string]]>([
  ["calendar.dismissReminder", ["Se descartará tu recordatorio pendiente para un evento del calendario predeterminado. El evento se mantendrá y nadie recibirá avisos.",
    "既定の予定表のこの予定について、時刻を過ぎた自分のリマインダーを解除します。予定は変更せず、誰にも通知しません。", reminder]],
  ["calendar.snoozeReminder", ["Se pospondrá tu recordatorio hasta la nueva hora UTC, antes del inicio del evento. El evento se mantendrá y nadie recibirá avisos.",
    "時刻を過ぎた自分のリマインダーを予定の開始前に指定した新しい時刻（UTC）まで延期します。予定は変更せず、誰にも通知しません。", reminder]],
  ["calendar.appointment", ["Se agregará una cita a tu calendario predeterminado sin enviar invitaciones.",
    "既定のカレンダーに個人の予定を追加します。招待は送信しません。", create]],
  ["calendar.invite", ["Se creará una reunión en tu calendario predeterminado y se enviarán invitaciones a todas las direcciones indicadas.",
    "既定のカレンダーに会議を作成し、表示されたすべてのアドレスに招待を送信します。", create]],
  ["calendar.named.appointment", ["Se agregará una cita al otro calendario de tu propiedad que seleccionaste sin enviar invitaciones.",
    "選択した自分の他の予定表に個人の予定を追加します。招待は送信しません。", create]],
  ["calendar.named.invite", ["Se creará una reunión en el otro calendario de tu propiedad que seleccionaste y se enviarán invitaciones a todas las direcciones indicadas.",
    "選択した自分の他の予定表に会議を作成し、表示されたすべてのアドレスに招待を送信します。", create]],
  ["calendar.rescheduleAppointment", ["Se cambiará la hora de esta cita o de esta única instancia sin enviar invitaciones.",
    "この予定または繰り返し予定のこの回だけの日時を変更します。招待は送信しません。", move]],
  ["calendar.rescheduleMeeting", ["Se cambiará la hora de esta reunión o instancia que organizas y se notificará a todos los asistentes.",
    "自分が主催するこの会議またはこの回だけの日時を変更し、出席者全員に通知します。", move]],
  ["calendar.deleteAppointment", ["Se eliminará esta cita o esta única instancia sin enviar avisos.",
    "この予定または繰り返し予定のこの回だけを削除します。通知は送信しません。", remove]],
  ["calendar.cancel", ["Se cancelará esta reunión o instancia que organizas, se avisará a todos los asistentes y se moverá a Elementos eliminados.",
    "自分が主催するこの会議またはこの回だけをキャンセルして出席者全員に通知し、削除済みアイテムに移動します。", remove]],
  ["calendar.accept", ["Se aceptará esta invitación o instancia y se enviará tu respuesta al organizador.",
    "この招待またはこの回だけを承諾し、回答を主催者に送信します。", reply]],
  ["calendar.tentativelyAccept", ["Se aceptará provisionalmente esta invitación o instancia y se enviará tu respuesta al organizador.",
    "この招待またはこの回だけを仮承諾し、回答を主催者に送信します。", reply]],
  ["calendar.decline", ["Se rechazará esta invitación o instancia y se enviará tu respuesta al organizador. El evento podría desaparecer de tu calendario.",
    "この招待またはこの回だけを辞退し、回答を主催者に送信します。予定がカレンダーから消える場合があります。", reply]],
]);

export function calendarApproval(change: ChangeContract): ApprovedChange {
  const { op, label } = change.operation;
  // Event changes use the same role, occurrence and notification rules on each owned calendar.
  const action = actions.get(op) ?? (op.startsWith("calendar.named.") ? actions.get(op.replace("calendar.named.", "calendar.")) : undefined);
  if (!action) throw new Error("Unreviewed calendar action");
  const [es, ja, verify] = action;
  return {
    change, scope: "personal", submitLabel: label,
    translations: {
      es: {
        consequence: es, changed: "Revisa el calendario y el evento antes de solicitar otra aprobación.",
        reconcile: verify[0] + " No repitas la acción si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: ja, changed: "カレンダーと予定を確認してから、改めて承認を依頼してください。",
        reconcile: verify[1] + "結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
}
