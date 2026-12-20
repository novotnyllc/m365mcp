import { placementSpecs } from "../site-placement.ts";
import { defineRead, type ReadContract } from "../contracts.ts";
import { siteNavigationSpecs } from "../site-navigation.ts";

function siteLabel(en: string, es: string, ja: string) {
  return { en: "SharePoint · " + en, es: "SharePoint · " + es, ja: "SharePoint · " + ja };
}

const labels = {
  "sharepoint.sites.operations": ["List operations to track on this site", "Ver operaciones para seguir en este sitio", "このサイトで追跡する操作の一覧"],
  "sharepoint.lists.operations": ["List operations to track on this list", "Ver operaciones para seguir en esta lista", "このリストで追跡する操作の一覧"],
  "sharepoint.sites.operation": ["Track one site operation", "Seguir una operación del sitio", "サイトの操作の進捗を確認"],
  "sharepoint.lists.operation": ["Track one list operation", "Seguir una operación de la lista", "リストの操作の進捗を確認"],
  "sharepoint.columns.siteFormat": ["Check a site column’s number, currency or date format", "Ver el formato numérico, monetario o de fecha de una columna del sitio", "サイト列の数値、通貨、日付の書式を確認"],
  "sharepoint.columns.listFormat": ["Check a list column’s number, currency or date format", "Ver el formato numérico, monetario o de fecha de una columna de la lista", "リスト列の数値、通貨、日付の書式を確認"],
  "sharepoint.items.titles": ["Read item titles from one list", "Leer los títulos de elementos de una lista", "リストの項目タイトルを一覧表示"],
  "sharepoint.versions.title": ["Read the title of an earlier item version", "Leer el título de una versión anterior del elemento", "以前のバージョンの項目タイトルを確認"],
  "sharepoint.pages.verticalPartsAt": ["Identify web parts in the vertical section", "Identificar elementos web de la sección vertical", "縦セクションの Web パーツの種類を確認"],
  "sharepoint.pages.columnPartsAt": ["Identify web parts in a selected page column", "Identificar elementos web de una columna de la página", "ページの指定列の Web パーツの種類を確認"],
} as const;
const guid = "11111111-2222-4333-8444-555555555555";
const examples = { siteId: "example.sharepoint.com," + guid + "," + guid, guid, id: "1",
  siteOperationId: "contentTypeCopy,0x0101", listItemId: "1", versionId: "1.0" };

export const heldSiteNavigation: readonly ReadContract[] = Object.freeze(siteNavigationSpecs().map(spec => {
  const [en, es, ja] = labels[spec.op];
  const example = Object.fromEntries(Object.entries(spec.args).map(([key, type]) => [key, examples[type]]));
  return defineRead({ ...spec, label: siteLabel(en, es, ja), example, terms: [en, es, ja].join(" "),
    description: en + " within the verified SharePoint site." + (spec.documentation === "sitepage-getwebpartsbyposition" ?
      " Returns each web part’s type and, when available, its title and data version (dataVersion)." : "") });
}));

const placementLabels: Record<string, [string, string, string]> = {
  "sharepoint.pages.verticalPartAtIndex": ["Check a sidebar web part at its index", "Comprobar un elemento lateral por índice", "縦セクションの指定位置の Web パーツを確認"],
  "sharepoint.pages.columnPartAtIndex": ["Check a column web part at its index", "Comprobar un elemento de columna por índice", "列の指定位置の Web パーツを確認"],
  "sharepoint.pages.verticalPositionAtIndex": ["Confirm the sidebar web part’s position", "Verificar la posición del elemento lateral", "縦セクションの Web パーツの位置を再確認"],
  "sharepoint.pages.columnPositionAtIndex": ["Confirm the column web part’s position", "Verificar la posición del elemento de columna", "列の Web パーツの位置を再確認"],
};
export const heldPagePlacements: readonly ReadContract[] = Object.freeze(placementSpecs().map(spec => {
  const [en, es, ja] = placementLabels[spec.op]!;
  const example = Object.fromEntries(Object.entries(spec.args).map(([key, type]) =>
    [key, type === "integer" ? 1 : key === "partId" && type === "id" ? "1_" + guid : examples[type]]));
  return defineRead({ ...spec, label: siteLabel(en, es, ja), example, terms: [en, es, ja].join(" "),
    description: en + (spec.documentation === "webpart-get" ?
      ". Use the SharePoint index from 0 through 9 exactly as supplied. Check the selected web part’s identity and type, including its title and data version (dataVersion) when available." :
      ". Check the same web part before and after reading its location. No page text or settings are returned.") });
}));
