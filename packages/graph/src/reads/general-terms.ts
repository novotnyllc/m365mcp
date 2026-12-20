import { defineRead, type ReadContract } from "../contracts.ts";
import { generalTermSpecs } from "../general-terms.ts";

const labels = {
  "sharepoint.terms.languages": ["Check general term store languages", "Ver los idiomas del almacén general", "共通用語ストアの言語を確認"],
  "sharepoint.terms.groups": ["Find a global term group by exact name", "Buscar un grupo global de términos por nombre exacto", "グローバル用語グループを完全な名前で検索"],
  "sharepoint.terms.group": ["Check a global term group", "Ver un grupo global de términos", "グローバル用語グループを確認"],
  "sharepoint.terms.sets": ["List term sets in a global group", "Ver conjuntos de términos de un grupo global", "グローバル グループの用語セットを一覧表示"],
  "sharepoint.terms.set": ["Check a global term set’s names", "Ver los nombres de un conjunto global de términos", "グローバル用語セットの名前を確認"],
  "sharepoint.terms.terms": ["Browse top-level global terms", "Ver los términos globales de primer nivel", "グローバル用語の最上位を参照"],
  "sharepoint.terms.children": ["Browse narrower global terms", "Ver términos globales secundarios", "グローバル用語の下位用語を参照"],
  "sharepoint.terms.term": ["Check labels of a global term", "Ver etiquetas de un término global", "グローバル用語のラベルを確認"],
  "sharepoint.terms.groupTerm": ["Check a term within its global group", "Ver un término en su grupo global", "グローバル グループ内の用語を確認"],
  "sharepoint.terms.relations": ["Check pin and reuse types under a global set", "Ver tipos de relación de un conjunto global", "グローバル用語セットの関係の種類を確認"],
  "sharepoint.terms.termRelations": ["Check pin and reuse types for a global term", "Ver tipos de relación de un término global", "グローバル用語の関係の種類を確認"],
} as const;
export const generalTermReads: readonly ReadContract[] = Object.freeze(generalTermSpecs().map(spec => {
  const [en, es, ja] = labels[spec.op];
  const example = Object.fromEntries(Object.keys("args" in spec ? spec.args : {}).map(key =>
    [key, key === "name" ? "Products" : "11111111-2222-4333-8444-555555555555"]));
  return defineRead({ ...spec, label: { en, es, ja }, example, terms: "taxonomy metadata tags taxonomía etiquetas 分類 用語",
    description: en + ". Read general term store metadata only. Site groups, linked terms and changes are excluded." });
}));
