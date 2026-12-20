import { defineRead } from "../contracts.ts";
import { exampleDriveId } from "../drive-example.ts";
import { sharingSpecs } from "../file-sharing.ts";

const [status, roles] = sharingSpecs();
const example = { driveId: exampleDriveId, driveItemId: "01ABCDEF" };

export const sharingReads = [
  defineRead({
    ...status, example,
    label: { en: "Check an item’s sharing indicator", es: "Consultar si se ha compartido un elemento", ja: "項目の共有状況を確認" },
    description: "Check whether an item in your business drive has a sharing marker. A missing marker does not prove the item is private.",
    terms: "shared file folder access compartido carpeta 共有 ファイル フォルダー",
  }),
  defineRead({
    ...roles, example,
    label: { en: "List sharing roles", es: "Ver roles de acceso compartido", ja: "共有ロールを一覧表示" },
    description: "List the sharing roles Microsoft returns for the checked item, including inherited roles. Access can be partial. Names and links are omitted.",
    terms: "permission role read write owner permisos propietario 権限 読み取り 書き込み 所有者",
  }),
] as const;
