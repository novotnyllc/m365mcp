import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import { plannerChanges } from "@m365mcp/graph/src/changes/planner.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

export const plannerAction = (id: string) => plannerChanges.some(change => change.right.id === id);

export function plannerApproval(change: ChangeContract): ApprovedChange {
  if (!plannerChanges.includes(change)) throw new Error("Unreviewed Planner change");
  const { op, label } = change.operation;
  const step = op === "tasks.planner.checkStep";
  const bucket = op === "tasks.planner.moveBucket";
  const unassigned = op === "tasks.planner.moveUnassigned";
  const es = step ? "Cambiará la marca de un paso existente sin solicitar que se complete la tarea." :
    bucket ? "Cambiará el orden relativo de dos depósitos del mismo plan. No se moverán tareas entre depósitos. Puede haber otros depósitos entre los dos. Solo se protege la versión del depósito que se mueve." :
    "Cambiará el orden relativo de dos tareas del mismo plan y columna. Puede haber otras tareas entre las dos. Solo se protege la versión del formato de la tarea que se mueve. La otra tarea o la columna pueden cambiar al mismo tiempo.";
  const ja = step ? "既存のチェック項目を一つ変更します。タスクの完了は要求しません。" :
    bucket ? "同じプランのバケット二つの前後関係を変更します。タスクは別のバケットに移動しません。間に別のバケットが入る場合があります。更新時にバージョンを確認できるのは移動するバケットだけです。" :
    "同じプランの同じ列にあるタスク二つの前後関係を変更します。間に別のタスクが入る場合があります。更新時にバージョンを確認できるのは移動するタスクの表示形式だけです。もう一方のタスクや列が同時に変更される場合があります。";
  return {
    change, scope: "shared", submitLabel: label,
    translations: {
      es: {
        consequence: es + (unassigned ? " El orden también se aplicará a futuros responsables sin orden propio." : "") +
          " Los miembros del plan podrán ver el cambio y recibir notificaciones.",
        changed: "Revisa el estado actual del plan antes de solicitar otra aprobación.",
        reconcile: (step ? "Comprueba la marca del paso en Planner." : "Comprueba el orden de ambos elementos en la misma vista de Planner.") +
          " No repitas la acción si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: ja + (unassigned ? " この順序は独自の並び順がない今後の担当者にも適用されます。" : "") +
          "プランのメンバーに変更が表示され、通知が届く場合があります。",
        changed: "プランの最新の状態を確認してから、再度承認を依頼してください。",
        reconcile: (step ? "Planner でチェック項目の状態を確認してください。" : "Planner の同じビューで両方の項目の順序を確認してください。") +
          "結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
}

const labels = new Map<string, [string, string, string]>([
  ["Plan fingerprint", ["Plan fingerprint", "Huella del plan", "プランの識別用ハッシュ"]],
  ["Bucket fingerprint", ["Bucket fingerprint", "Huella del depósito", "バケットの識別用ハッシュ"]],
  ["Task", ["Task", "Tarea", "タスク"]], ["Bucket", ["Bucket", "Depósito", "バケット"]],
  ["Item version", ["Item version", "Versión del elemento", "項目のバージョン"]],
  ["Anchor version", ["Reference item version", "Versión del elemento de referencia", "比較項目のバージョン"]],
  ["Progress column", ["Progress column", "Columna de progreso", "進捗列"]],
  ["Relative to", ["Relative to", "En relación con", "比較対象"]],
  ["Current position", ["Current position", "Posición actual", "現在の位置"]],
  ["New position", ["New position", "Nueva posición", "新しい位置"]],
  ["Checklist step", ["Checklist step", "Paso de la lista", "チェック項目"]],
  ["Current isChecked", ["Current state", "Estado actual", "現在の状態"]],
  ["New isChecked", ["New state", "Nuevo estado", "新しい状態"]],
  ["Shared impact", ["Shared impact", "Efecto compartido", "共有先への影響"]],
]);
const states = new Map<string, [string, string, string]>([
  ["true", ["Checked", "Marcado", "オン"]], ["false", ["Unchecked", "Sin marcar", "オフ"]],
  ["before", ["Before", "Antes", "前"]], ["after", ["After", "Después", "後"]],
  ["not started", ["Not started", "Sin iniciar", "未着手"]], ["in progress", ["In progress", "En curso", "進行中"]],
  ["completed", ["Completed", "Completada", "完了"]],
]);

export function plannerField(field: EffectReview["fields"][number], locale: "en" | "es" | "ja", consequence: string) {
  const i = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  const label = labels.get(field.label)?.[i];
  const value = field.label === "Shared impact" ? consequence :
    field.label.endsWith(" isChecked") || field.label.endsWith(" position") || field.label === "Progress column"
      ? states.get(field.value)?.[i] : field.value;
  if (!label || !value) throw new Error("Unexpected Planner review field");
  return { label, value };
}
