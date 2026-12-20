import { defineRead, type ReadContract } from "../contracts.ts";
import { exampleDriveId } from "../drive-example.ts";
import { defaultSpecs, libraryHistorySpecs, librarySpecs, navigationSpecs } from "../file-locations.ts";

const examples = {
  teams: { teamId: "11111111-2222-3333-4444-555555555555" },
  shared: { groupId: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee" },
  sharepoint: { siteId: "example.sharepoint.com,11111111-2222-3333-4444-555555555555,aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee" },
};
const labels = {
  "files.teams.libraries": ["List libraries for a joined team", "Ver bibliotecas de un equipo al que pertenezco", "参加チームのライブラリを一覧表示"],
  "files.shared.library": ["Find a group’s default library", "Ver la biblioteca predeterminada de un grupo", "グループの既定ライブラリを確認"],
  "files.sharepoint.libraries": ["List libraries on a SharePoint site", "Ver bibliotecas de un sitio de SharePoint", "SharePoint サイトのライブラリを一覧表示"],
  "files.sharepoint.default": ["Find a SharePoint site’s default library", "Ver la biblioteca predeterminada de un sitio de SharePoint", "SharePoint サイトの既定ライブラリを確認"],
  "files.teams.root": ["List top-level items in a team library", "Ver elementos de primer nivel de una biblioteca de equipo", "チームのライブラリの最上位の項目を一覧表示"],
  "files.shared.root": ["List top-level items in a group’s default library", "Ver elementos de primer nivel de la biblioteca predeterminada de un grupo", "グループの既定ライブラリの最上位の項目を一覧表示"],
  "files.sharepoint.root": ["List top-level items in a SharePoint library", "Ver elementos de primer nivel de una biblioteca de SharePoint", "SharePoint ライブラリの最上位の項目を一覧表示"],
} as const;
const terms = {
  teams: "directly joined team files equipo ドキュメント チーム",
  shared: "shared group library grupo compartido グループ 共有",
  sharepoint: "SharePoint site library sitio biblioteca サイト ライブラリ",
};
export const locationReads: readonly ReadContract[] = Object.freeze(librarySpecs().map(spec => {
  const [en, es, ja] = labels[spec.op as keyof typeof labels];
  const root = spec.target === "drives";
  const detail = root ? "Show names, sizes and modification times only." : "Return library names and protected references.";
  return defineRead({
    ...spec, source: "Files", label: { en, es, ja }, terms: terms[spec.library],
    example: { ...examples[spec.library], ...(root && { driveId: exampleDriveId }) },
    description: en + ". " + detail + " File contents and sharing links are excluded.",
  });
}));

const navigationLabels = {
  "files.teams.browse": ["Browse the top level of a team library", "Explorar el primer nivel de una biblioteca de equipo", "チーム ライブラリの最上位を参照"],
  "files.shared.browse": ["Browse the top level of a group library", "Explorar el primer nivel de una biblioteca de grupo", "グループ ライブラリの最上位を参照"],
  "files.sharepoint.browse": ["Browse the top level of a SharePoint library", "Explorar el primer nivel de una biblioteca de SharePoint", "SharePoint ライブラリの最上位を参照"],
  "files.teams.children": ["List files and subfolders in a team folder", "Ver archivos y subcarpetas de una carpeta de equipo", "チームのフォルダー内のファイルとサブフォルダーを一覧表示"],
  "files.shared.children": ["List files and subfolders in a group folder", "Ver archivos y subcarpetas de una carpeta de grupo", "グループのフォルダー内のファイルとサブフォルダーを一覧表示"],
  "files.sharepoint.children": ["List files and subfolders in a SharePoint folder", "Ver archivos y subcarpetas de una carpeta de SharePoint", "SharePoint フォルダー内のファイルとサブフォルダーを一覧表示"],
  "files.teams.get": ["Inspect one team file or folder", "Consultar un archivo o una carpeta de equipo", "チームのファイルまたはフォルダーの詳細を確認"],
  "files.shared.get": ["Inspect one group file or folder", "Consultar un archivo o una carpeta de grupo", "グループのファイルまたはフォルダーの詳細を確認"],
  "files.sharepoint.get": ["Inspect one SharePoint file or folder", "Consultar un archivo o una carpeta de SharePoint", "SharePoint のファイルまたはフォルダーの詳細を確認"],
} as const;

export const navigationReads: readonly ReadContract[] = Object.freeze(navigationSpecs().map(spec => {
  const [en, es, ja] = navigationLabels[spec.op as keyof typeof navigationLabels];
  return defineRead({
    ...spec, source: "Files", label: { en, es, ja }, terms: terms[spec.library] + " folder subfolders carpeta フォルダー",
    example: { ...examples[spec.library], driveId: exampleDriveId, ...("driveItemId" in spec.args && { driveItemId: "AB123" }) },
    description: en + ". Return protected references, names, sizes, folder counts and timestamps only. No contents or sharing links.",
  });
}));

const defaultLabels = {
  "files.shared.default.get": ["Inspect an item in a group’s default library", "Consultar un elemento de la biblioteca predeterminada de un grupo", "グループの既定ライブラリの項目を確認"],
  "files.shared.default.children": ["List a folder in a group’s default library", "Ver una carpeta de la biblioteca predeterminada de un grupo", "グループの既定ライブラリのフォルダー内を一覧表示"],
  "files.sharepoint.default.get": ["Inspect an item in a site’s default library", "Consultar un elemento de la biblioteca predeterminada de un sitio", "サイトの既定ライブラリの項目を確認"],
  "files.sharepoint.default.children": ["List a folder in a site’s default library", "Ver una carpeta de la biblioteca predeterminada de un sitio", "サイトの既定ライブラリのフォルダー内を一覧表示"],
} as const;

export const defaultItemReads: readonly ReadContract[] = Object.freeze(defaultSpecs().map(spec => {
  const [en, es, ja] = defaultLabels[spec.op as keyof typeof defaultLabels];
  return defineRead({
    ...spec, source: "Files", label: { en, es, ja }, terms: terms[spec.library],
    example: { ...examples[spec.library], driveId: exampleDriveId, driveItemId: "AB123" },
    description: en + ". Check the selected default library and return names, sizes, folder counts and timestamps. No contents, new references or sharing links.",
  });
}));

export const libraryHistoryReads: readonly ReadContract[] = Object.freeze(libraryHistorySpecs().map(spec => {
  const site = spec.library === "sharepoint";
  const delta = spec.documentation === "driveitem-delta";
  const action = delta ? ["Track changes", "Ver cambios", "変更を追跡"] : spec.paging === "single" ?
    ["Inspect one file version", "Consultar una versión de archivo", "ファイルのバージョンを確認"] :
    ["List file versions", "Ver versiones de archivo", "ファイルのバージョンを一覧表示"];
  const label = {
    en: action[0] + (site ? " in a site’s default library" : " in a group’s default library"),
    es: action[1] + (site ? " en la biblioteca predeterminada de un sitio" : " en la biblioteca predeterminada de un grupo"),
    ja: (site ? "サイト" : "グループ") + "の既定ライブラリの" + action[2],
  };
  return defineRead({
    ...spec, source: "Files", label, terms: terms[spec.library] + " history historial 履歴",
    example: { ...examples[spec.library], driveId: exampleDriveId, ...(!delta && { driveItemId: "AB123" }),
      ...(spec.paging === "single" && { versionId: "2.0" }) },
    description: label.en + ". " + (delta ?
      "Report current names and removals using temporary markers. Intermediate changes may be absent. Use the last occurrence of a marker." :
      "Check the selected file before and after reading version sizes and modification dates. Excludes editors and file contents."),
  });
}));
