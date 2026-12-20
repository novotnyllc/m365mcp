import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string]>([
  ["Site", ["Sitio", "サイト"]],
  ["List", ["Lista", "リスト"]],
  ["List ID", ["Id. de lista", "リスト ID"]],
  ["Item ID", ["Id. de elemento", "項目 ID"]],
  ["Current title", ["Título actual", "現在のタイトル"]],
  ["New title", ["Nuevo título", "変更後のタイトル"]],
]);

export function siteField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  if (label === "Current title" && value === "null") value = "";
  return { label: locale === "en" ? label : labels.get(label)?.[locale === "es" ? 0 : 1] ?? label, value };
}

export function siteApproval(change: ChangeContract): ApprovedChange {
  const create = change.operation.op === "sharepoint.items.create";
  if (!create && change.operation.op !== "sharepoint.items.rename") throw new Error("Unreviewed SharePoint action");
  return {
    change, scope: "shared", submitLabel: create
      ? { en: "Create list item", es: "Crear elemento de lista", ja: "リスト項目を作成" }
      : { en: "Change item title", es: "Cambiar título del elemento", ja: "項目のタイトルを変更" },
    translations: {
      es: {
        consequence: "El permiso de Microsoft abarca todos los sitios que puedes editar. Si apruebas este cambio, SharePoint " +
          (create ? "creará un elemento con el título propuesto. Otros campos pueden tomar los valores predeterminados de la lista."
            : "solo cambiará el título de este elemento.") +
          " Quienes tengan acceso a la lista verán el cambio. Las reglas de la lista pueden enviar avisos o iniciar flujos de trabajo.",
        changed: create ? "La lista ha cambiado. Comprueba el destino y revisa una propuesta nueva."
          : "El elemento de la lista ha cambiado. Vuelve a leerlo y revisa una propuesta nueva.",
        reconcile: create ? "Comprueba si SharePoint ya contiene un elemento con este título antes de solicitar otro."
          : "Comprueba el título y el historial de versiones del elemento en SharePoint antes de solicitar otro cambio.",
      },
      ja: {
        consequence: "Microsoft の権限は編集できるすべてのサイトに及びます。この変更を承認すると、SharePoint は" +
          (create ? "指定されたタイトルでリスト項目を 1 件作成します。他のフィールドにはリストの既定値が入る場合があります。"
            : "このリスト項目のタイトルだけを変更します。") +
          "リストにアクセスできる人に変更が表示されます。リストのルールにより通知が送信されたりワークフローが実行されたりする場合があります。",
        changed: create ? "リストが変更されました。作成先を確認し、新しい提案を確認してください。"
          : "リスト項目が変更されました。再読み込みして新しい提案を確認してください。",
        reconcile: create ? "再度作成を依頼する前に、SharePoint で同じタイトルの項目があるか確認してください。"
          : "再度変更を依頼する前に、SharePoint で項目のタイトルとバージョン履歴を確認してください。",
      },
    },
  };
}
