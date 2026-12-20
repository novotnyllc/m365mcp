import { defineRead, type ReadContract } from "../contracts.ts";
import { exampleDriveId } from "../drive-example.ts";
import { ownerLookupSpecs, ownerRoleSpecs } from "../file-owner.ts";
import { libraryLookupSpecs, libraryRoleSpecs } from "../file-locations.ts";

const locations = {
  drives: ["the selected business drive", "la unidad empresarial seleccionada", "選択した業務用ドライブ"],
  me: ["my default drive", "mi unidad predeterminada", "自分の既定ドライブ"],
  users: ["my signed-in account’s drive", "la unidad de mi cuenta actual", "サインイン中のアカウントのドライブ"],
  groups: ["a group’s default library", "la biblioteca predeterminada de un grupo", "グループの既定ライブラリ"],
  sites: ["a site’s default library", "la biblioteca predeterminada de un sitio", "サイトの既定ライブラリ"],
} as const;
const values: Record<string, string> = {
  driveId: exampleDriveId, driveItemId: "File", permissionId: "1", rootId: "root", q: "Project plan", name: "Project plan.docx",
  groupId: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
  siteId: "example.sharepoint.com,11111111-2222-3333-4444-555555555555,aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
};

export const selectorReads: readonly ReadContract[] = Object.freeze([...ownerLookupSpecs(), ...libraryLookupSpecs()].map(spec => {
  const [en, es, ja] = locations[spec.target as keyof typeof locations];
  const search = spec.documentation === "driveitem-search";
  const label = search ? { en: "Search " + en, es: "Buscar en " + es, ja: ja + "を検索" } :
    { en: "Check a top-level file name in " + en, es: "Consultar un archivo en la raíz de " + es, ja: ja + "の直下のファイル名を確認" };
  return defineRead({
    ...spec, source: "Files", label, terms: label.en + " archivo búsqueda ファイル",
    description: label.en + ". " + (search ? "Matches can include file contents. " :
      "Use one exact simple name ending in .txt, .docx, .pptx or .xlsx. ") +
      "Return names and sizes only. No contents, links or new file references.",
    example: Object.fromEntries(Object.keys(spec.args ?? {}).map(key => [key, values[key]])),
  });
}));

export const roleReads: readonly ReadContract[] = Object.freeze([...ownerRoleSpecs(), ...libraryRoleSpecs()].map(spec => {
  const [en, es, ja] = locations[spec.target as keyof typeof locations];
  const label = spec.paging === "page" ?
    { en: "List visible file roles in " + en, es: "Enumerar roles visibles de archivo en " + es, ja: ja + "のファイルで確認できるロールを一覧表示" } :
    { en: "Check one file permission in " + en, es: "Consultar un permiso de archivo en " + es, ja: ja + "のファイル権限を確認" };
  return defineRead({
    ...spec, source: "Files", label, terms: label.en + " sharing permisos 共有",
    description: label.en + ". Show only roles and protected permission references. Graph may limit visibility. Excludes identities, invitations and links.",
    example: Object.fromEntries(Object.keys(spec.args ?? {}).map(key => [key, values[key]])),
  });
}));
