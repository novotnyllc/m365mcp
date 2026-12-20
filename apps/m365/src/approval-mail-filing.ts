import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import { categoryRule, filingChanges, folderCategory } from "@m365mcp/graph/src/changes/mail-filing.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

export const filingAction = (op: string) => filingChanges.some(c => c.operation.op === op);

export function filingApproval(change: ChangeContract): ApprovedChange {
  if (!filingChanges.includes(change)) throw new Error("Unreviewed filing change");
  if (change === categoryRule) return {
    change, scope: "personal", submitLabel: { en: "Create disabled rule", es: "Crear regla desactivada", ja: "無効なルールを作成" },
    translations: {
      es: {
        consequence: "Se añadirá una regla desactivada al final de la lista. Si se activa en Outlook, asignará esta categoría a los nuevos mensajes cuyo asunto contenga el texto indicado. Las reglas anteriores pueden impedir que se aplique. Las reglas siguientes se seguirán procesando. Quienes tengan acceso podrán ver la regla y las categorías. Un cambio simultáneo puede alterar el orden.",
        changed: "Revisa la categoría y el orden actual de las reglas en Outlook.",
        reconcile: "Comprueba en Outlook si la regla ya existe, su posición y si está activada antes de volver a intentarlo.",
      },
      ja: {
        consequence: "無効なルールを末尾に追加します。後で Outlook で有効にすると、指定した文字列を件名に含む新着メールにこの分類項目が付きます。先行ルールによっては適用されません。後続ルールも処理されます。アクセス権を持つ人にはルールと分類項目が表示される場合があります。同時編集で順序が変わる可能性があります。",
        changed: "Outlook で分類項目とルールの現在の順序を確認してください。",
        reconcile: "再試行の前に Outlook でルールの有無、順序、有効状態を確認してください。",
      },
    },
  };
  const category = change === folderCategory;
  return {
    change, scope: "personal",
    submitLabel: category ? { en: "Change category", es: "Cambiar categoría", ja: "分類項目を変更" } :
      { en: "Change flag", es: "Cambiar marca", ja: "フラグを変更" },
    translations: {
      es: {
        consequence: (category ? "Se cambiará solo esta categoría. Outlook recibirá la lista completa revisada." :
          "Se cambiará solo la marca de seguimiento. Se excluyen las marcas con fecha o completadas.") +
          " Quienes tengan acceso podrán ver el cambio. Se comprueba la versión, pero todavía se podría perder una edición simultánea en Outlook.",
        changed: "Comprueba la carpeta, el mensaje y la versión en Outlook antes de revisar el cambio de nuevo.",
        reconcile: "Comprueba las categorías y la marca del mensaje en Outlook antes de volver a intentarlo.",
      },
      ja: {
        consequence: (category ? "この分類項目だけを変更します。確認済みの分類項目の一覧全体が Outlook に送られます。" :
          "フォローアップのフラグだけを変更します。日付付きのフラグと完了済みのフラグは対象外です。") +
          "アクセス権を持つ人にも変更が表示されます。バージョンを確認しますが、Outlook での同時編集が失われる可能性があります。",
        changed: "Outlook でフォルダー、メール、最新のバージョンを確認してから変更内容を再確認してください。",
        reconcile: "再試行する前に Outlook でメールの分類項目とフラグを確認してください。",
      },
    },
  };
}

const labels: Record<string, [string, string]> = {
  "Source folder": ["Carpeta de origen", "移動元フォルダー"], "Current subject": ["Asunto actual", "現在の件名"],
  "Original FROM": ["Remitente original", "元の差出人"], Received: ["Recibido", "受信日時"],
  "Before categories": ["Categorías actuales", "変更前の分類項目"], "After categories": ["Categorías finales", "変更後の分類項目"],
  "Add category": ["Añadir categoría", "追加する分類項目"], "Remove category": ["Quitar categoría", "削除する分類項目"],
  "Before flag": ["Marca actual", "変更前のフラグ"], "After flag": ["Marca final", "変更後のフラグ"],
  "Inbox rule": ["Regla de la bandeja de entrada", "受信トレイのルール"], "Rule position": ["Posición", "ルールの順序"],
  "Subject contains": ["El asunto contiene", "件名に含む文字列"], "Category if enabled": ["Categoría si se activa", "有効化後の分類項目"],
};
export function filingField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const title = labels[label];
  if (!title) throw new Error("Unreviewed filing field");
  if (label === "Before flag" || label === "After flag") {
    const words = value === "flagged" ? { en: "Flagged", es: "Con marca", ja: "フラグあり" } :
      { en: "Not flagged", es: "Sin marca", ja: "フラグなし" };
    value = words[locale];
  }
  return { label: locale === "en" ? label : title[locale === "es" ? 0 : 1], value };
}
