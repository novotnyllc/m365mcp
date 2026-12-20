import { defineRead, type ReadContract } from "../contracts.ts";
import { profileSummarySpecs } from "../people-summary.ts";
import { colleagueFacets } from "../people-facets.ts";

type Choice = [en: string, es: string, ja: string, fields: string];
const choices: Record<string, [select: Choice, detail: Choice]> = {
  skills: [
    ["Select a colleague’s skill", "Elegir una aptitud de un colega", "同僚のスキルを選択", "skill names"],
    ["Colleague · Check mentoring tags for a skill", "Colega · Ver etiquetas de mentoría de una aptitud", "同僚のスキルの指導や学習のタグを確認", "skill proficiency and collaboration tags"],
  ],
  projects: [
    ["Select a colleague’s project", "Elegir un proyecto de un colega", "同僚のプロジェクトを選択", "project names"],
    ["Colleague · Check a project’s collaboration tags", "Colega · Ver etiquetas de colaboración de un proyecto", "同僚のプロジェクトの協力タグを確認", "project collaboration tags"],
  ],
  interests: [
    ["Select a colleague’s interest", "Elegir un interés de un colega", "同僚の関心分野を選択", "interest names"],
    ["Colleague · Check mentoring tags for an interest", "Colega · Ver etiquetas de mentoría de un interés", "同僚の関心分野の指導や学習のタグを確認", "collaboration tags for one interest"],
  ],
  languages: [
    ["Select a colleague’s language", "Elegir un idioma de un colega", "同僚の言語を選択", "language names"],
    ["Colleague · Check spoken and written proficiency", "Colega · Consultar el dominio oral y escrito", "同僚の会話と読み書きの習熟度を確認", "speaking, writing and reading proficiency"],
  ],
  positions: [
    ["Select a colleague’s role by job title", "Elegir un puesto de un colega por su cargo", "役職名で同僚の職歴を選択", "job titles"],
    ["Check a colleague’s role dates", "Ver las fechas de un puesto de un colega", "同僚の在職期間を確認", "role start and end dates and whether the role is current"],
  ],
  educationalActivities: [
    ["Select a colleague’s school", "Elegir un centro educativo de un colega", "同僚の学校を選択", "school names"],
    ["Check a colleague’s graduation date", "Consultar la fecha de graduación de un colega", "同僚の卒業年月を確認", "the completion month and year"],
  ],
  certifications: [
    ["Select a colleague’s certification", "Elegir una certificación de un colega", "同僚の認定資格を選択", "certification names"],
    ["Colleague · Check a certification’s validity dates", "Colega · Consultar la vigencia de una certificación", "同僚の認定資格の有効期間を確認", "issuer, start date and expiration date"],
  ],
  awards: [
    ["Select a colleague’s award", "Elegir un premio de un colega", "同僚の受賞歴を選択", "award names"],
    ["Colleague · Check an award’s issuer and dates", "Colega · Consultar el emisor y las fechas de un premio", "同僚の受賞歴の授与団体と日付を確認", "awarding body, award date and last profile update"],
  ],
  patents: [
    ["Select a colleague’s patent", "Elegir una patente de un colega", "同僚の特許を選択", "patent titles"],
    ["Colleague · Check a patent’s status and issuer", "Colega · Consultar el estado y el emisor de una patente", "同僚の特許の状態と発行機関を確認", "patent issuer, issue date and pending status"],
  ],
  publications: [
    ["Select a colleague’s publication", "Elegir una publicación de un colega", "同僚の出版物を選択", "publication titles"],
    ["Colleague · Check a publication’s publisher and dates", "Colega · Consultar la editorial y las fechas de una publicación", "同僚の出版元と日付を確認", "publisher, publication date and last profile update"],
  ],
  names: [
    ["Select a colleague’s display name", "Elegir un nombre visible de un colega", "同僚の表示名を選択", "profile display names"],
    ["Colleague · Check the language of a display name", "Colega · Consultar el idioma de un nombre visible", "同僚の表示名の言語を確認", "language tag and last update for a display name"],
  ],
  account: [
    ["Select a colleague’s preferred language", "Elegir el idioma preferido de un colega", "同僚の優先言語を選択", "preferred language and region codes"],
    ["Colleague · Check when a language preference changed", "Colega · Ver la última modificación de la preferencia de idioma", "同僚の優先言語の更新日時を確認", "preferred language and region code and the entry’s last update"],
  ],
  emails: [
    ["Colleague · Check for a work email entry", "Colega · Buscar un registro de correo laboral", "同僚の勤務先メールの登録を確認", "work email types only, without addresses"],
    ["Colleague · Check when a work email entry changed", "Colega · Ver cuándo cambió un registro de correo laboral", "同僚の勤務先メールの更新日時を確認", "work email type and last update, without the address"],
  ],
  phones: [
    ["Colleague · Check for a business phone or fax entry", "Colega · Buscar un registro de teléfono o fax laboral", "同僚の勤務先の電話やファクスの登録を確認", "business phone and fax types only, without numbers"],
    ["Colleague · Check when a business phone entry changed", "Colega · Ver la actualización de un teléfono laboral", "同僚の勤務先電話の更新日時を確認", "business phone or fax type and last update, without the number"],
  ],
  addresses: [
    ["Select a colleague’s work region", "Elegir la región laboral de un colega", "同僚の勤務地域を選択", "business address type and country or region, without street addresses"],
    ["Colleague · Check when a work region entry changed", "Colega · Ver la actualización de una región laboral", "同僚の勤務地域の更新日時を確認", "business address type, country or region and last update"],
  ],
  webAccounts: [
    ["Select a colleague’s web service", "Elegir un servicio web de un colega", "同僚のウェブサービスを選択", "web service names without usernames or links"],
    ["Colleague · Check when a web service entry changed", "Colega · Ver la actualización de un servicio web", "同僚のウェブサービスの更新日時を確認", "service name and last update, without usernames or links"],
  ],
  websites: [
    ["Select a colleague’s site by name", "Elegir un sitio de un colega por nombre", "名前で同僚のサイトを選択", "website names without links"],
    ["Colleague · Check when a website entry changed", "Colega · Ver la actualización de un sitio del perfil", "同僚のウェブサイトの登録更新日時を確認", "website name and last profile update, without links"],
  ],
};

export const facetReads: readonly ReadContract[] = colleagueFacets().flatMap(({ name, list, item }) => {
  const pair = choices[name];
  if (!pair) throw new Error("Missing colleague entry labels");
  return [list, item].map(spec => {
    const select = spec.paging === "page";
    const [en, es, ja, fields] = pair[select ? 0 : 1];
    const example = { userId: "11111111-1111-4111-8111-111111111111", ...(!select && { entryId: "ExampleEntry" }) };
    const scope = select ? " Select one record for an independent detail request." : " Requires the same member and selected record.";
    return defineRead({ ...spec, source: "Profile", label: { en, es, ja }, terms: [en, es, ja].join(" "), example,
      description: "For one verified colleague, read " + fields + " from entries visible to the organization or everyone." + scope });
  });
});

const [self, colleague] = profileSummarySpecs();
export const profileSummaries: readonly ReadContract[] = [
  defineRead({
    ...self, source: "Profile", example: {},
    label: { en: "Check my profile names and skills", es: "Consultar nombres y aptitudes de mi perfil", ja: "自分のプロフィールの表示名とスキルを確認" },
    description: "Read up to ten display names and ten skill names from your profile. Larger or incomplete summaries are withheld.",
    terms: "profile names skills nombres aptitudes perfil 表示名 スキル プロフィール",
  }),
  defineRead({
    ...colleague, source: "Profile", example: { userId: "11111111-1111-4111-8111-111111111111" },
    label: { en: "Check a colleague’s names and skills", es: "Consultar nombres y aptitudes de un colega", ja: "同僚の表示名とスキルを確認" },
    description: "Read up to ten display names and ten skill names for one verified colleague. Every entry must be visible to the organization or everyone. Larger or incomplete summaries are withheld.",
    terms: "colleague profile names skills colega nombres aptitudes 同僚 表示名 スキル",
  }),
];
