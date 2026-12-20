import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string, string]>([
  ["Destination", ["Your default OneNote location", "Tu ubicación predeterminada de OneNote", "自分の OneNote の既定の保存先"]],
  ["New notebook name", ["New notebook name", "Nombre del nuevo bloc de notas", "新しいノートブック名"]],
  ["New section name", ["New section name", "Nombre de la nueva sección", "新しいセクション名"]],
  ["New section group name", ["New section group name", "Nombre del nuevo grupo de secciones", "新しいセクション グループ名"]],
  ["Notebook", ["Notebook you own", "Bloc de notas de tu propiedad", "自分が所有するノートブック"]],
  ["Notebook ID", ["Notebook ID", "Id. del bloc de notas", "ノートブック ID"]],
  ["Shared with others", ["Shared with others", "Compartido con otras personas", "他のユーザーと共有"]],
  ["Section", ["Section", "Sección", "セクション"]],
  ["Section ID", ["Section ID", "Id. de sección", "セクション ID"]],
  ["Page", ["Page", "Página", "ページ"]],
  ["Page ID", ["Page ID", "Id. de página", "ページ ID"]],
  ["Last modified", ["Last modified", "Última modificación", "最終更新日時"]],
  ["New title", ["Page title", "Título de la página", "ページのタイトル"]],
  ["New text", ["Text to add", "Texto que se añadirá", "追加するテキスト"]],
  ["Concurrency", ["Concurrent edits", "Ediciones simultáneas", "同時編集"]],
]);

export function notesField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const index = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  if (label === "Shared with others" && (value === "true" || value === "false")) {
    value = value === "true" ? (locale === "es" ? "Sí" : locale === "ja" ? "はい" : "Yes") : locale === "ja" ? "いいえ" : "No";
  } else if (label === "Concurrency" && value === "The destination can change after the last check. There is no atomic version check.") {
    if (locale === "es") value = "El destino puede cambiar entre la última comprobación y el momento de guardar.";
    if (locale === "ja") value = "最終確認から保存までの間に変更先が変わる場合があります。";
  }
  return { label: labels.get(label)?.[index] ?? label, value };
}

export function notesApproval(change: ChangeContract): ApprovedChange {
  const { op, label } = change.operation;
  if (op === "onenote.createNotebook" || op === "onenote.createSection" || op === "onenote.createSectionGroup") {
    const root = op === "onenote.createNotebook";
    const section = op === "onenote.createSection";
    const es = root ? "un bloc de notas" : section ? "una sección" : "un grupo de secciones";
    const ja = root ? "ノートブック" : section ? "セクション" : "セクション グループ";
    return {
      change, scope: root ? "personal" : "shared", submitLabel: label,
      translations: {
        es: {
          consequence: root ? "Se creará un bloc de notas en tu ubicación predeterminada de OneNote. No se cambiarán los permisos para compartir."
            : "Se creará " + es + " en el bloc de notas seleccionado. Quienes tengan acceso a ese bloc podrán ver el nombre.",
          changed: "Comprueba el destino y el nombre en OneNote antes de solicitar otra aprobación.",
          reconcile: "Comprueba en OneNote si ya existe " + es + " con este nombre. No repitas la acción si el resultado sigue siendo incierto. Cada nueva solicitud requiere otra aprobación.",
        },
        ja: {
          consequence: root ? "自分の OneNote の既定の保存先にノートブックを作成します。共有設定は変更しません。"
            : "選択したノートブックに" + ja + "を作成します。ノートブックにアクセスできる人に名前が表示されます。",
          changed: "OneNote で保存先と名前を確認してから、改めて承認を依頼してください。",
          reconcile: "OneNote で同じ名前の" + ja + "があるか確認してください。結果が不明な間は作成を繰り返さないでください。新しいリクエストには改めて承認が必要です。",
        },
      },
    };
  }
  const create = op === "onenote.createPage";
  if (!create && op !== "onenote.appendPage") throw new Error("Unreviewed OneNote action");
  return {
    change, scope: "shared", submitLabel: label,
    translations: {
      es: {
        consequence: create ? "Se creará una página en esta sección. Quienes tengan acceso al bloc de notas podrán ver el título y el texto."
          : "Se añadirá un párrafo al final de esta página. Quienes tengan acceso al bloc de notas podrán ver el texto añadido.",
        changed: "El destino ha cambiado. Comprueba el bloc de notas y la sección en OneNote antes de solicitar otra aprobación.",
        reconcile: create ? "Busca la nueva página en la sección de OneNote. No vuelvas a crearla si el resultado sigue siendo incierto. Cada nueva solicitud requiere otra aprobación."
          : "Busca el nuevo párrafo al final de la página en OneNote. No repitas la solicitud.",
      },
      ja: {
        consequence: create ? "このセクションにページを作成します。ノートブックにアクセスできる人にタイトルと本文が表示されます。"
          : "このページの末尾に段落を追加します。ノートブックにアクセスできる人に追加したテキストが表示されます。",
        changed: "変更先が変わりました。OneNote でノートブックとセクションを確認し、改めて承認を依頼してください。",
        reconcile: create ? "OneNote のセクションで新しいページを確認してください。結果が不明な間は作成を繰り返さないでください。新しいリクエストには改めて承認が必要です。"
          : "OneNote でページ末尾に新しい段落があるか確認してください。同じ操作を繰り返さないでください。",
      },
    },
  };
}
