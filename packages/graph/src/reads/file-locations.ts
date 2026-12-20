import { defineRead, type ReadContract } from "../contracts.ts";
import { exampleDriveId } from "../drive-example.ts";
import { librarySpecs } from "../file-locations.ts";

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
