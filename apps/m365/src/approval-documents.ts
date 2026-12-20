import type { ChangeContract } from "@m365mcp/graph/src/change.ts";
import type { EffectReview } from "@m365mcp/graph/src/effects.ts";
import type { ApprovedChange } from "./effects.ts";

const labels = new Map<string, [string, string, string]>([
  ["Drive", ["Your business drive ID", "Id. de tu unidad de trabajo", "自分の職場用ドライブ ID"]],
  ["Site", ["Site ID", "Id. del sitio", "サイト ID"]],
  ["Parent ID", ["Parent ID", "Id. del elemento superior", "親項目 ID"]],
  ["Folder path", ["Folder path in this drive", "Ruta de la carpeta en esta unidad", "このドライブ内のフォルダーのパス"]],
  ["Folder", ["Destination folder", "Carpeta de destino", "保存先フォルダー"]],
  ["File", ["File to replace", "Archivo que se reemplazará", "置き換えるファイル"]],
  ["Item ID", ["Item ID", "Id. del elemento", "項目 ID"]],
  ["Version", ["Current version", "Versión actual", "現在のバージョン"]],
  ["Current SHA-256", ["Current SHA-256", "SHA-256 actual", "現在の SHA-256"]],
  ["Source file", ["Source file", "Archivo de origen", "コピー元ファイル"]],
  ["Source version SHA-256", ["Source version fingerprint", "Huella de la versión de origen", "コピー元のバージョンのハッシュ"]],
  ["Copied text (JSON)", ["Copied text (JSON string)", "Texto copiado (cadena JSON)", "コピーするテキスト（JSON 文字列）"]],
  ["New file", ["New file name", "Nombre del archivo nuevo", "新しいファイル名"]],
  ["Data cells", ["Values on the Data sheet", "Valores de la hoja Data", "Data シートの値"]],
  ["Text", ["File text", "Texto del archivo", "ファイルのテキスト"]],
  ["Find", ["Text to replace", "Texto que se reemplazará", "置換前のテキスト"]],
  ["Replacement", ["Replacement text", "Texto de reemplazo", "置換後のテキスト"]],
  ["New size in bytes", ["New size in bytes", "Nuevo tamaño en bytes", "変更後のサイズ（バイト）"]],
  ["New SHA-256", ["New SHA-256", "Nuevo SHA-256", "変更後の SHA-256"]],
]);

export function documentField({ label, value }: EffectReview["fields"][number], locale: "en" | "es" | "ja") {
  return { label: labels.get(label)?.[locale === "en" ? 0 : locale === "es" ? 1 : 2] ?? label, value };
}

export function documentApproval(change: ChangeContract): ApprovedChange {
  const { op, label } = change.operation;
  const match = /^files\.(text|docx|pptx)\.(create|createInRoot|replace|replaceInRoot)$/.exec(op);
  const workbook = op === "files.xlsx.createInRoot";
  const copy = op === "files.text.copyInRoot";
  if (!match && !workbook && !copy) throw new Error("Unreviewed file action");
  const create = copy || workbook || match?.[2]?.startsWith("create");
  const home = op.endsWith("InRoot");
  const office = match?.[1] !== "text";
  const es = copy ? "Se creará un archivo nuevo con el texto revisado y se conservará el original. No se incluirán cambios posteriores ni el historial. Si el nombre ya existe, se detendrá la carga." :
    workbook ? "Se creará un libro con el texto y los enteros indicados en la hoja Data, sin fórmulas. Se solicita detener la carga si el nombre ya existe. Si el servicio ignora esta condición, podría reemplazar un archivo existente." :
    create ? "Se creará un archivo en esta carpeta. Si el nombre ya existe, la carga debe detenerse."
    : "Se reemplazará el archivo entero tras una sustitución literal de texto. Se excluirán los cambios sin guardar. Si el servicio ignora la condición de versión, podrían perderse cambios simultáneos." +
      (office ? " Se reconstruirá el archivo de Office y el diseño podría cambiar." : "");
  const ja = copy ? "確認したテキストを新しいファイルにコピーし、元のファイルは変更しません。後の変更やバージョン履歴は含まれません。同じ名前がある場合、アップロードは中止されます。" :
    workbook ? "Data シートに表示された文字列と整数だけを含む新しいブックを作成します。数式は含みません。同じ名前がある場合は中止を要求しますが、サービスが条件を無視すると既存ファイルが置き換わるおそれがあります。" :
    create ? "このフォルダーにファイルを 1 件作成します。同じ名前がある場合、アップロードは中止される必要があります。"
    : "指定した文字列を 1 か所置換し、ファイル全体を置き換えます。未保存の変更は含まれません。サービスがバージョン条件を無視した場合、同時編集の内容が失われることがあります。" +
      (office ? "Office ファイルを再構築するため、レイアウトが変わる場合があります。" : "");
  return {
    change, scope: "shared", submitLabel: create ? label :
      { en: "Replace entire file", es: "Reemplazar archivo completo", ja: "ファイル全体を置き換える" },
    translations: {
      es: {
        consequence: es + " Quienes tengan acceso a la carpeta podrán ver el resultado." +
          (home ? " Solo se admite la raíz de tu OneDrive de trabajo. Para confirmar el cambio, deben coincidir los bytes guardados y los metadatos." :
            " El éxito confirma que el proveedor aceptó la carga y que los metadatos coinciden. No se vuelven a leer los bytes almacenados."),
        changed: "Comprueba la carpeta, el nombre y la última versión en OneDrive antes de pedir otra revisión.",
        reconcile: "Comprueba el nombre, el contenido y el historial de versiones en OneDrive. No repitas la carga si el resultado sigue siendo incierto.",
      },
      ja: {
        consequence: ja + "フォルダーにアクセスできる人に結果が表示されます。" +
          (home ? "対象は自分の職場用 OneDrive のルートのみです。保存後のバイト列とメタデータの一致を確認してから成功と判定します。" :
            "成功は、プロバイダーがアップロードを受け付け、ファイルのメタデータが一致したことを示します。保存されたバイト列は読み直しません。"),
        changed: "OneDrive でフォルダー、名前、最新バージョンを確認してから、改めて承認を依頼してください。",
        reconcile: "OneDrive でファイル名、内容、バージョン履歴を確認してください。結果が不明な間は再アップロードしないでください。",
      },
    },
  };
}
