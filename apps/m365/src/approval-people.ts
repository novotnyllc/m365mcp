import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const fields = new Map<string, [string, string, string]>([
  ["contactId", ["Contact ID in your default folder", "Id. del contacto en tu carpeta predeterminada", "既定のフォルダーの連絡先 ID"]],
  ["folderId", ["Custom folder ID", "Id. de carpeta personalizada", "カスタムフォルダー ID"]],
  ["New givenName", ["Given name", "Nombre", "名"]],
  ["New surname", ["Surname", "Apellidos", "姓"]],
  ["Concurrency", ["Concurrent edits", "Ediciones simultáneas", "同時編集"]],
]);

export function peopleField(op: string, { label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  const local = (en: string, es: string, ja: string) => ({ en, es, ja })[locale];
  const index = locale === "en" ? 0 : locale === "es" ? 1 : 2;
  const child = op === "people.contacts.createChildFolder";
  const rename = op === "people.contacts.renameFolder";
  if (label === "Destination") {
    return { label: op === "people.contacts.create"
      ? local("Your default Outlook contacts folder", "Tu carpeta predeterminada de contactos de Outlook", "自分の Outlook の既定の連絡先フォルダー")
      : local("Your top-level contact folders", "Tus carpetas de contactos de nivel superior", "自分の最上位の連絡先フォルダー"), value };
  }
  if (label === "Current displayName") {
    const name = child ? local("Parent folder", "Carpeta principal", "親フォルダー")
      : rename ? local("Current folder name", "Nombre actual de la carpeta", "現在のフォルダー名")
      : op === "people.contacts.createInFolder" ? local("Destination folder", "Carpeta de destino", "保存先フォルダー")
      : local("Current contact name", "Nombre actual del contacto", "現在の連絡先の表示名");
    return { label: name, value };
  }
  if (label === "New displayName") {
    return { label: op === "people.contacts.update" ? local("New display name", "Nuevo nombre visible", "変更後の表示名")
      : child ? local("New subfolder name", "Nombre de la nueva subcarpeta", "新しいサブフォルダー名")
      : local("New folder name", "Nuevo nombre de carpeta", "新しいフォルダー名"), value };
  }
  if (label === "Concurrency") {
    if (value !== "A simultaneous change after the final check may be lost. There is no atomic version check.") {
      throw new Error("Unexpected contact advisory");
    }
    value = rename || op === "people.contacts.update"
      ? local("A simultaneous rename after the last check may be lost.", "Podría perderse otro cambio de nombre tras la última comprobación.",
        "最終確認後に他のユーザーが変更した名前が失われる場合があります。")
      : local("The destination folder can change after the last check.", "La carpeta de destino puede cambiar después de la última comprobación.",
        "最終確認後に保存先フォルダーが変わる場合があります。");
  }
  const translated = fields.get(label);
  if (!translated) throw new Error("Unreviewed contact field");
  return { label: translated[index], value };
}

const visibility: [string, string] = [" Quienes tengan acceso a la carpeta podrán ver el nombre. No se enviarán mensajes ni invitaciones.",
  "フォルダーにアクセスできる人に氏名が表示されます。メッセージや招待は送信しません。"];
const text = new Map<string, { es: string; ja: string; verify: [string, string] }>([
  ["people.contacts.create", {
    es: "Se guardarán el nombre y los apellidos en tu carpeta predeterminada de contactos de Outlook." + visibility[0],
    ja: "自分の Outlook の既定の連絡先フォルダーに氏名を保存します。" + visibility[1],
    verify: ["si ya existe este contacto en tu carpeta predeterminada", "既定のフォルダーに同じ氏名の連絡先があるか"],
  }],
  ["people.contacts.createInFolder", {
    es: "Se guardarán el nombre y los apellidos en la carpeta de contactos personalizada seleccionada." + visibility[0],
    ja: "選択したカスタム連絡先フォルダーに氏名を保存します。" + visibility[1],
    verify: ["si ya existe este contacto en la carpeta seleccionada", "選択したフォルダーに同じ氏名の連絡先があるか"],
  }],
  ["people.contacts.createFolder", {
    es: "Se creará una carpeta de contactos de nivel superior. Quienes tengan acceso podrán ver el nombre. No se concederán nuevos permisos.",
    ja: "最上位に連絡先フォルダーを作成します。アクセスできる人に名前が表示されます。新しいアクセス権は付与しません。",
    verify: ["si ya existe una carpeta de contactos con este nombre", "同じ名前の連絡先フォルダーがあるか"],
  }],
  ["people.contacts.createChildFolder", {
    es: "Se creará una subcarpeta de contactos en esta carpeta. Quienes tengan acceso podrán ver el nombre.",
    ja: "このフォルダーに連絡先のサブフォルダーを作成します。アクセスできる人に名前が表示されます。",
    verify: ["si la carpeta seleccionada ya contiene esta subcarpeta", "選択したフォルダーに同名のサブフォルダーがあるか"],
  }],
  ["people.contacts.renameFolder", {
    es: "Quienes tengan acceso podrán ver el nuevo nombre de esta carpeta. Podría perderse otro cambio de nombre simultáneo.",
    ja: "アクセスできる人にこのフォルダーの新しい名前が表示されます。同時に行われた名前の変更が失われる場合があります。",
    verify: ["el nombre de la carpeta de contactos", "連絡先フォルダーの名前"],
  }],
  ["people.contacts.update", {
    es: "Se cambiará el nombre visible de este contacto. Quienes tengan acceso podrán verlo. Podría perderse otro cambio de nombre simultáneo.",
    ja: "連絡先の表示名を変更します。アクセスできる人に表示されます。同時に行われた名前の変更が失われる場合があります。",
    verify: ["el nombre visible del contacto", "連絡先の表示名"],
  }],
  ["people.contacts.delete", {
    es: "Se eliminarán el contacto y todos sus datos guardados. Otras personas podrían perder el acceso. Si Outlook ignora la comprobación de versión, podrían perderse cambios posteriores.",
    ja: "この連絡先と保存されている詳細を削除します。他のユーザーが参照できなくなる場合があります。Outlook がバージョン確認を無視すると、確認後の変更が失われる場合があります。",
    verify: ["la carpeta predeterminada de contactos y Elementos eliminados", "既定の連絡先フォルダーと削除済みアイテム"],
  }],
]);

export function peopleApproval(change: ChangeContract): ApprovedChange {
  const { op, label } = change.operation;
  const copy = text.get(op);
  if (!copy) throw new Error("Unreviewed contact action");
  return {
    change, scope: "personal", submitLabel: label,
    translations: {
      es: {
        consequence: copy.es, changed: "Revisa el contacto o la carpeta en Outlook antes de solicitar otra aprobación.",
        reconcile: "Comprueba en Outlook " + copy.verify[0] + ". No repitas la acción si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: copy.ja, changed: "Outlook で連絡先またはフォルダーを確認してから、改めて承認を依頼してください。",
        reconcile: "Outlook で" + copy.verify[1] + "を確認してください。結果が不明な間は操作を繰り返さないでください。",
      },
    },
  };
}
