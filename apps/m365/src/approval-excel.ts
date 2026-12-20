import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string, string]>([
  ["Drive", ["Your business drive ID", "Id. de tu unidad de trabajo", "自分の職場用ドライブ ID"]],
  ["Folder", ["Workbook folder", "Carpeta del libro", "ブックのフォルダー"]],
  ["Workbook", ["Workbook", "Libro de Excel", "ブック"]],
  ["Item ID", ["Workbook ID", "Id. del libro", "ブック ID"]],
  ["Version", ["Current version", "Versión actual", "現在のバージョン"]],
  ["Worksheet", ["Worksheet", "Hoja de cálculo", "ワークシート"]],
  ["Cell", ["Target cell", "Celda de destino", "投稿先のセル"]],
  ["Comment", ["Comment to post", "Comentario que se publicará", "投稿するコメント"]],
]);

export function excelField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const text = labels.get(label);
  if (!text) throw new Error("Unreviewed Excel field");
  return { label: text[locale === "en" ? 0 : locale === "es" ? 1 : 2], value };
}

export function excelApproval(change: ChangeContract): ApprovedChange {
  if (change.operation.op === "excel.worksheets.add") return {
    change, scope: "shared", submitLabel: change.operation.label,
    translations: {
      es: {
        consequence: "Excel guardará una hoja nueva, vacía y visible. Podrán verla quienes tengan acceso al libro ahora o en el futuro. Pueden recalcularse fórmulas y ejecutarse automatizaciones. Otras personas pueden editar el libro después de la última comprobación. Aquí no se puede deshacer la acción.",
        changed: "El libro o sus hojas han cambiado. Vuelve a consultarlos y revisa una nueva propuesta.",
        reconcile: "Busca esta hoja en el libro de Excel. No repitas la acción si el resultado sigue siendo incierto. Cada nueva solicitud requiere otra aprobación.",
      },
      ja: {
        consequence: "Excel に空白のワークシートを 1 枚追加して保存します。現在または今後ブックを閲覧できる人に表示されます。数式の再計算や自動処理が実行される場合があります。最終確認後も他の人がブックを編集できます。ここでは操作を取り消せません。",
        changed: "ブックまたはシートが変更されました。もう一度読み取り、新しい提案を確認してください。",
        reconcile: "Excel でこのシートがあるか確認してください。結果が不明な間は再実行しないでください。新しいリクエストには改めて承認が必要です。",
      },
    },
  };
  if (change.operation.op !== "excel.comments.create") throw new Error("Unreviewed Excel action");
  return {
    change, scope: "shared", submitLabel: change.operation.label,
    translations: {
      es: {
        consequence: "Se publicará un comentario de texto sin formato. Podrán verlo quienes tengan acceso al libro ahora o en el futuro. Excel podría enviar notificaciones. Si alguien cambia el nombre de la hoja o la reemplaza tras la última comprobación, el comentario podría publicarse en otra hoja. Aquí no se puede deshacer la acción.",
        changed: "El libro o la hoja ha cambiado. Vuelve a consultarlos y revisa una nueva propuesta.",
        reconcile: "Busca tu comentario en el libro y la celda de Excel. No lo vuelvas a publicar si el resultado sigue siendo incierto. Cada nueva solicitud requiere otra aprobación.",
      },
      ja: {
        consequence: "プレーンテキストのコメントを 1 件投稿します。現在または今後ブックを閲覧できる人に表示され、Excel から通知が届くことがあります。最終確認後にシート名の変更やシートの入れ替えがあると、別のシートに投稿される可能性があります。ここでは投稿を取り消せません。",
        changed: "ブックまたはシートが変更されました。もう一度読み取り、新しい提案を確認してください。",
        reconcile: "Excel でブックとセルを開き、自分のコメントを確認してください。結果が不明な間は再投稿しないでください。新しいリクエストには改めて承認が必要です。",
      },
    },
  };
}
