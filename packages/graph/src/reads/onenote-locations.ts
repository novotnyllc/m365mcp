import { defineRead, type ReadContract } from "../contracts.ts";
import { locationMediaSpecs, locationSpecs, topics } from "../onenote-locations.ts";

const labels: Record<string, [string, string, string]> = {
  notebooks: ["List notebooks", "Ver blocs de notas", "ノートブック一覧"],
  sectionGroups: ["List section groups", "Ver grupos de secciones", "セクション グループ一覧"],
  sections: ["List sections", "Ver secciones", "セクション一覧"],
  pages: ["List page titles", "Ver títulos de página", "ページのタイトル一覧"],
  notebookGroups: ["List section groups in a notebook", "Ver grupos de secciones de un bloc", "ノートブック内のセクション グループ一覧"],
  notebookSections: ["List sections in a notebook", "Ver secciones de un bloc", "ノートブック内のセクション一覧"],
  childGroups: ["List nested section groups", "Ver subgrupos de secciones", "下位セクション グループ一覧"],
  groupSections: ["List sections in a section group", "Ver secciones de un grupo", "セクション グループ内のセクション一覧"],
  sectionPages: ["List page titles in a section", "Ver títulos de página en una sección", "セクション内のページ タイトル一覧"],
  notebook: ["Check one notebook", "Consultar un bloc de notas", "ノートブックの確認"],
  sectionGroup: ["Check one section group", "Consultar un grupo de secciones", "セクション グループの確認"],
  section: ["Check one section", "Consultar una sección", "セクションの確認"],
  page: ["Check one page title", "Consultar el título de una página", "ページ タイトルの確認"],
  recent: ["List recently accessed notebooks", "Ver blocs de notas recientes", "最近使用したノートブック一覧"],
};
const locations = {
  groups: ["OneNote in a Microsoft 365 group", "OneNote de un grupo de Microsoft 365", "Microsoft 365 グループの OneNote", "in a group you belong to directly"],
  sites: ["OneNote on a SharePoint site", "OneNote de un sitio de SharePoint", "SharePoint サイトの OneNote", "on a verified SharePoint site in your organization"],
  me: ["My accessible notebooks", "Mis blocs de notas accesibles", "アクセスできるノートブック", "across your own and shared notebooks"],
};

export const locationReads: readonly ReadContract[] = Object.freeze(locationSpecs().map(spec => {
  const label = labels[spec.op.split(".")[2] ?? ""];
  const location = locations[spec.target];
  if (!label) throw new Error("Missing OneNote label");
  const [en, es, ja] = label;
  const recent = spec.op === "onenote.me.recent";
  return defineRead({
    ...spec, topic: topics[spec.target],
    label: { en: location[0] + " · " + en, es: location[1] + " · " + es, ja: location[2] + "の" + ja },
    description: recent ? "Read names of recently accessed notebooks. Choose whether to include notebooks you own."
      : en + " " + location[3] + ". Read names, dates and location details without page bodies or links.",
    terms: ["OneNote", ...location, ...label].join(" "),
  });
}));

// Kept separate from location metadata so a prior grant cannot acquire content.
export const locationMediaReads: readonly ReadContract[] = Object.freeze(locationMediaSpecs().map(spec => {
  const [en, es, ja, where] = locations[spec.target];
  const text = spec.binary === "noteLocationText";
  return defineRead({
    ...spec, topic: topics[spec.target],
    label: {
      en: en + (text ? " · Read page text" : " · Read a small text attachment or JPEG"),
      es: es + (text ? " · Leer el texto de una página" : " · Leer un adjunto de texto o una imagen JPEG pequeños"),
      ja: ja + (text ? " のページのテキストを読む" : " の小さなテキスト添付ファイルまたは JPEG を読む"),
    },
    terms: "OneNote " + (text ? "page text página ページ" : "text attachment JPEG adjunto 添付ファイル") + " " + en,
    description: text ? "Read up to 4,096 characters of plain text from a selected page " + where + ". Omit links and media."
      : "Read one of the first ten attachments or images on a selected page " + where +
        ". Accept plain text up to 4,096 bytes or a JPEG up to 10,000 bytes. Image metadata may be present.",
  });
}));
