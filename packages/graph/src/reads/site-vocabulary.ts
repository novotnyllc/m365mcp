import { defineRead, type ReadContract } from "../contracts.ts";
import { vocabularySpecs } from "../site-vocabulary.ts";

const titles: Record<string, readonly [string, string, string]> = {
  root: ["Check the group’s SharePoint site", "Ver el sitio de SharePoint del grupo", "グループの SharePoint サイトを確認"],
  languages: ["Read the default term store language", "Ver el idioma predeterminado del almacén", "用語ストアの既定言語を確認"],
  groups: ["Find a local term group by name", "Buscar un grupo local de términos por nombre", "名前でローカル用語グループを検索"],
  group: ["Verify a local term group", "Verificar un grupo local de términos", "ローカル用語グループを確認"],
  sets: ["List local term sets", "Ver conjuntos locales de términos", "ローカル用語セットを一覧表示"],
  set: ["Verify a local term set", "Verificar un conjunto local de términos", "ローカル用語セットを確認"],
  terms: ["Browse top-level local terms", "Ver términos locales de primer nivel", "最上位のローカル用語を確認"],
  children: ["Browse narrower local terms", "Ver términos locales secundarios", "下位のローカル用語を確認"],
  term: ["Read a local term’s labels", "Leer etiquetas de un término local", "ローカル用語のラベルを確認"],
  groupTerm: ["Check a term in its local group", "Ver un término en su grupo local", "ローカルグループで用語を確認"],
  relations: ["Check local term set relation types", "Ver relaciones del conjunto local", "ローカル用語セットの関係の種類を確認"],
  termRelations: ["Check local term relation types", "Ver relaciones del término local", "ローカル用語の関係の種類を確認"],
};
const guid = "11111111-2222-4333-8444-555555555555";
export const heldVocabularies: readonly ReadContract[] = Object.freeze(vocabularySpecs().map(spec => {
  const key = spec.op.slice(spec.topic.length + 1);
  const [english, spanish, japanese] = titles[key]!;
  const group = spec.topic === "sharepoint.groupSite";
  const en = english + (key === "root" ? "" : group ? " on my group’s site" : " on the selected site");
  const es = spanish + (key === "root" ? "" : group ? " en el sitio de mi grupo" : " en el sitio seleccionado");
  const ja = (key === "root" ? "" : group ? "所属グループのサイトで" : "選択したサイトで") + japanese;
  const example = Object.fromEntries(Object.keys(spec.args).map(name => [name,
    name === "name" ? "Products" : name === "siteId" ? "example.sharepoint.com," + guid + "," + guid : guid]));
  return defineRead({ ...spec, example, label: { en, es, ja }, terms: [en, es, ja].join(" "),
    description: en + (group ? ". Verify direct Microsoft 365 group membership." : ". Verify the selected site and tenant.") });
}));
