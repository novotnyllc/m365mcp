import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const publish = new Set([
  "teams.postChat", "teams.postChannel", "teams.replyChannel", "teams.quoteChat",
  "teams.mentionChat", "teams.mentionChannel", "teams.mentionReply",
  "teams.reactChat", "teams.reactPost", "teams.reactReply",
  "teams.unreactChat", "teams.unreactPost", "teams.unreactReply",
  "teams.forwardChat", "teams.forwardPost", "teams.forwardReply",
]);

export function chatVisibility(op: string) {
  return op === "teams.hideChat" || op === "teams.unhideChat";
}

export function visibilityField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const local = (en: string, es: string, ja: string) => ({ en, es, ja })[locale];
  if (label === "Destination") return { label: local("Chat", "Chat", "チャット"), value };
  if (label === "Participants") return { label: local("Participants", "Participantes", "参加者"), value };
  if (label === "Visibility" && (value === '"visible"' || value === '"hidden"')) {
    return { label: local("Current visibility in your chat list", "Estado actual en tu lista de chats", "自分のチャット一覧での現在の表示"),
      value: value === '"visible"' ? local("Visible", "Visible", "表示") : local("Hidden", "Oculto", "非表示") };
  }
  if (label === "Concurrency" && value === '"The chat or its visibility can change after the last check. There is no atomic version check."') {
    return {
      label: local("Concurrent changes", "Cambios simultáneos", "同時変更"),
      value: local("The chat or its visibility can change after the last check. There is no atomic version check.",
        "El chat o su visibilidad pueden cambiar entre la última comprobación y el momento de guardar.",
        "最終確認から保存までの間にチャットや表示状態が変わる場合があります。"),
    };
  }
  throw new Error("Unreviewed Teams visibility field");
}

export function unreadField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const local = (en: string, es: string, ja: string) => ({ en, es, ja })[locale];
  if (label === "Chat") {
    const { type, topic } = JSON.parse(value);
    const kind = type === "oneOnOne" ? local("One-on-one chat", "Chat individual", "1 対 1 のチャット") :
      type === "group" ? local("Group chat", "Chat de grupo", "グループ チャット") :
      type === "meeting" ? local("Meeting chat", "Chat de reunión", "会議チャット") : undefined;
    if (!kind) throw new Error("Unknown chat type");
    return { label: kind, value: topic === null ? local("No topic", "Sin tema", "トピックなし") : JSON.stringify(topic) };
  }
  if (label === "Participants") return { label: local(label, "Participantes", "参加者"), value };
  if (label === "Current read position (UTC)") return { label: local(label, "Posición de lectura actual (UTC)", "現在の既読位置（UTC）"), value };
  if (label === "Mark messages after this time unread (UTC)") {
    return { label: local(label, "Marcar como no leídos los mensajes posteriores a esta hora (UTC)", "この時刻より後を未読にする（UTC）"), value };
  }
  if (label === "Concurrency" && value === '"Your read position can change after the last check. There is no atomic version check."') {
    return { label: local("Concurrent changes", "Cambios simultáneos", "同時変更"),
      value: local(JSON.parse(value), "Tu posición de lectura puede cambiar entre la última comprobación y el guardado.",
        "最終確認から保存までの間に既読位置が変わる場合があります。") };
  }
  throw new Error("Unreviewed read marker field");
}

export function teamsApproval(change: ChangeContract): ApprovedChange {
  const { label, op } = change.operation;
  if (op === "teams.markUnreadAfter") return {
    change, scope: "shared", submitLabel: label,
    translations: {
      es: {
        consequence: "Tu posición de lectura retrocederá a la hora de creación del mensaje seleccionado. Los mensajes posteriores se marcarán como no leídos solo para ti. Esto no garantiza la retirada de confirmaciones de lectura.",
        changed: "Revisa la posición de lectura y el mensaje en Teams antes de solicitar otra aprobación.",
        reconcile: "Comprueba tu posición de lectura en Teams. La respuesta vacía de Microsoft no confirma el resultado. No repitas la acción si sigue siendo incierto.",
      },
      ja: {
        consequence: "選んだメッセージの作成時刻まで既読位置を戻します。それより後のメッセージが自分にだけ未読になります。開封確認が取り消される保証はありません。",
        changed: "Teams で現在の既読位置とメッセージを確認してから、再度承認を依頼してください。",
        reconcile: "Teams で既読位置を確認してください。Microsoft の空の応答からは結果を確認できません。結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
  if (chatVisibility(op)) {
    const hide = op === "teams.hideChat";
    // A shared target lock serializes changes to this chat. Only the caller's list is changed.
    return {
      change, scope: "shared", submitLabel: label,
      translations: {
        es: {
          consequence: hide ? "Se ocultará este chat en tu lista de chats. La actividad nueva puede hacer que vuelva a aparecer."
            : "Este chat volverá a aparecer en tu lista de chats.",
          changed: "Comprueba el chat y su visibilidad en Teams antes de solicitar otra aprobación.",
          reconcile: "Comprueba tu lista de chats en Teams. No repitas la acción si el resultado sigue siendo incierto.",
        },
        ja: {
          consequence: hide ? "自分のチャット一覧でこのチャットを非表示にします。新しいアクティビティがあると再表示される場合があります。"
            : "自分のチャット一覧にこのチャットを再表示します。",
          changed: "Teams でチャットと表示状態を確認してから、改めて承認を依頼してください。",
          reconcile: "Teams で自分のチャット一覧を確認してください。結果が不明な間は操作を繰り返さないでください。",
        },
      },
    };
  }
  if (!publish.has(op)) throw new Error("Unreviewed Teams action");
  const mention = op.startsWith("teams.mention");
  const forward = op.startsWith("teams.forward");
  const reaction = op.startsWith("teams.react") || op.startsWith("teams.unreact");
  const es = mention ? "Se publicará el mensaje y se notificará a la persona mencionada."
    : forward ? "El mensaje seleccionado se compartirá con los participantes del chat de destino." : label.es + ".";
  const ja = mention ? "メッセージを投稿し、メンションした相手に通知します。"
    : forward ? "選択したメッセージを転送先のチャット参加者と共有します。" : label.ja + "。";
  return {
    change, scope: "shared", submitLabel: label,
    translations: {
      es: {
        consequence: es + " Quienes tengan acceso al destino podrán verlo y recibir notificaciones." +
          (forward ? " El recibo de Microsoft no confirma qué mensaje se reenvió, quién lo reenvió ni el contenido exacto que aparece en el chat de destino." : ""),
        changed: "Revisa la conversación, el mensaje y los destinatarios actuales en Teams antes de solicitar otra aprobación.",
        reconcile: forward
          ? "En Teams, comprueba si el texto exacto del mensaje seleccionado aparece a tu nombre en el chat de destino. No repitas el reenvío si el resultado sigue siendo incierto."
          : reaction ? "Comprueba tu reacción al mensaje seleccionado en Teams. No repitas la acción si el resultado sigue siendo incierto."
          : "Comprueba el destino en Teams. No repitas la acción si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: ja + "送信先にアクセスできる人に表示され、通知が届く場合があります。" +
          (forward ? "Microsoft の受領通知では、誰がどのメッセージを転送したかも、転送先のチャットに表示された正確な内容も確認できません。" : ""),
        changed: "Teams で現在の会話、メッセージ、公開範囲を確認してから、改めて承認を依頼してください。",
        reconcile: forward
          ? "Teams の転送先のチャットで、選択したメッセージの本文がそのまま自分の名前で表示されているか確認してください。結果が不明な間は再度転送しないでください。"
          : reaction ? "Teams で選択したメッセージへの自分のリアクションを確認してください。結果が不明な間は操作を繰り返さないでください。"
          : "Teams で送信先を確認してください。結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
}
