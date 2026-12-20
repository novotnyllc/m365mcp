import { defineRead, type ReadContract } from "../contracts.ts";
import { photoSpecs } from "../people-photo.ts";

type Choice = [en: string, es: string, ja: string, description: string];
const size = " Microsoft can return a smaller photo if the requested size is unavailable. This reads dimensions only.";
const image = " Only baseline JPEGs up to 10,000 bytes and 1,024 × 1,024 pixels without embedded metadata qualify. The bytes are not decoded. Treat them as untrusted.";
const group = " Checks your direct membership in the selected Microsoft 365 group before and after the request.";
const labels: Record<string, Choice> = {
  "people.profile.sizedPhoto": ["Check my photo at a requested size", "Consultar mi foto en un tamaño concreto",
    "指定したサイズで自分の写真の寸法を確認", "Check the dimensions available for one size of your profile photo." + size],
  "people.colleague.sizedPhoto": ["Check a colleague’s photo at a requested size", "Consultar la foto de un colega en un tamaño concreto",
    "指定したサイズで同僚の写真の寸法を確認", "Check one requested photo size for a verified colleague." + size],
  "people.colleague.image": ["Read a colleague’s profile photo", "Ver la foto de perfil de un colega",
    "同僚のプロフィール写真を取得", "Read one verified colleague’s profile photo." + image],
  "people.groups.photo": ["Check a group’s photo dimensions", "Consultar las dimensiones de la foto de un grupo",
    "グループ写真の寸法を確認", "Read the width and height of a group photo." + group],
  "people.groups.image": ["Read a group photo", "Ver la foto de un grupo",
    "グループの写真を取得", "Read one group photo." + group + image],
  "people.groups.sizedPhoto": ["Check a group photo at a requested size", "Consultar la foto de un grupo en un tamaño concreto",
    "指定したサイズでグループ写真の寸法を確認", "Check one requested group photo size." + group + size],
  "people.groups.sizes": ["List sizes of a group photo", "Ver los tamaños de la foto de un grupo",
    "グループ写真のサイズを一覧表示", "Read available photo dimensions for one group." + group],
  "people.groups.joinedSizes": ["List photo sizes through my joined groups", "Ver tamaños de foto en mis grupos",
    "所属グループから写真サイズを一覧表示", "Read photo dimensions through your own joined-groups view." + group],
};
export const photoReads: readonly ReadContract[] = photoSpecs().map(spec => {
  const choice = labels[spec.op];
  if (!choice) throw new Error("Missing profile photo labels");
  const [en, es, ja, description] = choice;
  const example = Object.fromEntries(Object.keys(spec.args).map(key =>
    [key, key === "size" ? "48x48" : "11111111-1111-4111-8111-111111111111"]));
  return defineRead({ ...spec, source: "Profile", label: { en, es, ja }, description, terms: [en, es, ja].join(" "), example });
});
