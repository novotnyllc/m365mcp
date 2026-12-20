import { defineRead, type ReadContract, type ReadSpec } from "../contracts.ts";

const profile = {
  source: "Profile", target: "me", topic: "people.profile", scope: "User.Read", version: "beta",
  method: "GET", revision: "1", effect: "read",
} as const;
const text = { nullable: "string" } as const;
const title = { displayName: text } as const;
type Copy = Pick<ReadSpec, "label" | "description" | "terms">;

function collection(op: string, path: string, operationId: string, documentation: string, fields: ReadSpec["fields"], copy: Copy) {
  return defineRead({
    ...profile, op, path: "/me/profile/" + path, operationId, documentation, fields: { id: "id", ...fields },
    paging: "page", example: { limit: 5 }, produces: { field: "id", kind: op }, ...copy,
  });
}

// The audience is the value recorded by Graph. It does not identify actual
// viewers, group memberships or what any other user can read right now.
function visibility(from: string, path: string, key: string, operationId: string, documentation: string,
  label: ReadSpec["label"], terms: string, issuer = from) {
  return defineRead({
    ...profile, op: from + ".visibility", path: "/me/profile/" + path + "/{" + key + "}", operationId, documentation,
    args: { entryId: "id" }, ids: { [key]: "entryId" }, consumes: { entryId: { kind: issuer, from: [issuer] } },
    fields: { id: "id", allowedAudiences: text, lastModifiedDateTime: text }, paging: "single",
    example: { entryId: "exampleItem" }, label, terms,
    description: "Read the recorded audience and modification time of the selected profile entry. This cannot identify individual viewers.",
  });
}

export const profileReads: readonly ReadContract[] = [
  collection("people.profile.account", "account", "me.profile.ListAccount", "profile-list-accounts",
    { countryCode: text, userPersona: text }, {
      label: { en: "List my profile account regions and types", es: "Ver regiones y tipos de cuenta de mi perfil",
        ja: "自分のプロフィールの国コードと利用者区分を一覧表示" },
      description: "Read the country code and account category shown on your work profile.",
      terms: "my account country region category país región tipo cuenta perfil アカウント 地域 種別",
    }),
  collection("people.profile.addresses", "addresses", "me.profile.ListAddresses", "profile-list-addresses",
    { ...title, detail: { nullable: { type: text, city: text, state: text, countryOrRegion: text } } }, {
      label: { en: "List cities on my profile", es: "Ver ciudades de mi perfil", ja: "プロフィールの住所の都市一覧" },
      description: "Read address labels, types, cities, states and countries or regions. This can include home locations.",
      terms: "my profile addresses city country home direcciones ciudad país domicilio perfil 住所 都市 国 自宅",
    }),
  collection("people.profile.anniversaries", "anniversaries", "me.profile.ListAnniversaries", "profile-list-anniversaries",
    { type: text, date: text }, {
      label: { en: "List my profile anniversaries", es: "Ver aniversarios de mi perfil", ja: "プロフィールの記念日一覧" },
      description: "Read the dates and types of anniversaries on your profile, including personal dates such as birthdays.",
      terms: "profile anniversary birthday date aniversario cumpleaños fecha perfil 記念日 誕生日 日付",
    }),
  collection("people.profile.notes", "notes", "me.profile.ListNotes", "profile-list-notes", title, {
    label: { en: "List my profile note titles", es: "Ver títulos de notas de mi perfil", ja: "プロフィールのメモのタイトル一覧" },
    description: "Read the titles of notes on your work profile. Note bodies are omitted.",
    terms: "profile note titles títulos notas perfil プロフィール メモ タイトル",
  }),
  collection("people.profile.webAccounts", "webAccounts", "me.profile.ListWebAccounts", "profile-list-webaccounts",
    { service: { nullable: { name: text } } }, {
      label: { en: "List web services on my profile", es: "Ver servicios web de mi perfil", ja: "プロフィールのウェブサービス一覧" },
      description: "Read the service names of web accounts listed on your profile. Account identifiers and links are omitted.",
      terms: "web accounts social services profile cuentas servicios web perfil ウェブ アカウント サービス",
    }),
  collection("people.profile.websites", "websites", "me.profile.ListWebsites", "profile-list-websites", title, {
    label: { en: "List website names on my profile", es: "Ver nombres de sitios web de mi perfil", ja: "プロフィールのウェブサイト名一覧" },
    description: "Read the names of websites listed on your work profile. Links and descriptions are omitted.",
    terms: "website names profile sitios web perfil ウェブサイト 名前",
  }),
  visibility("people.profile.account", "account", "userAccountInformation-id", "me.profile.GetAccount", "useraccountinformation-get",
    { en: "Check my account entry’s visibility", es: "Ver la visibilidad de mi cuenta de perfil", ja: "アカウント情報の公開範囲を確認" },
    "profile account visibility audiencia cuenta perfil アカウント 公開範囲"),
  visibility("people.profile.addresses", "addresses", "itemAddress-id", "me.profile.GetAddresses", "itemaddress-get",
    { en: "Check a profile address’s visibility", es: "Ver la visibilidad de una dirección de mi perfil", ja: "住所の公開範囲を確認" },
    "profile address visibility audiencia dirección perfil 住所 公開範囲"),
  visibility("people.profile.anniversaries", "anniversaries", "personAnnualEvent-id", "me.profile.GetAnniversaries", "personanniversary-get",
    { en: "Check a profile anniversary’s visibility", es: "Ver la visibilidad de un aniversario de mi perfil", ja: "記念日の公開範囲を確認" },
    "profile birthday anniversary visibility audiencia cumpleaños aniversario 誕生日 記念日 公開範囲"),
  visibility("people.profile.notes", "notes", "personAnnotation-id", "me.profile.GetNotes", "personannotation-get",
    { en: "Check a profile note’s visibility", es: "Ver la visibilidad de una nota de mi perfil", ja: "プロフィールのメモの公開範囲を確認" },
    "profile note visibility audiencia nota perfil プロフィール メモ 公開範囲"),
  visibility("people.profile.webAccounts", "webAccounts", "webAccount-id", "me.profile.GetWebAccounts", "webaccount-get",
    { en: "Check a web account’s visibility", es: "Ver la visibilidad de una cuenta web", ja: "ウェブアカウントの公開範囲を確認" },
    "web account visibility audiencia cuenta web ウェブアカウント 公開範囲"),
  visibility("people.profile.websites", "websites", "personWebsite-id", "me.profile.GetWebsites", "personwebsite-get",
    { en: "Check a profile website’s visibility", es: "Ver la visibilidad de un sitio web de mi perfil", ja: "ウェブサイトの公開範囲を確認" },
    "profile website visibility audiencia sitio web ウェブサイト 公開範囲"),
];

// The existing list grants remain unchanged. Only these distinct selectors
// can issue the references accepted by the corresponding visibility grants.
function pair(name: string, path: string, operation: string, itemKey: string, itemDoc: string,
  fields: ReadSpec["fields"], select: ReadSpec["label"], audience: ReadSpec["label"], description: string) {
  const op = "people.profile." + name;
  const issuer = op + ".select";
  const terms = Object.values(select).join(" ") + " " + Object.values(audience).join(" ");
  return {
    selector: collection(issuer, path, "me.profile.List" + operation, "profile-list-" + path.toLowerCase(), fields,
      { label: select, terms, description: description + " Return a protected reference for each entry." }),
    audience: visibility(op, path, itemKey, "me.profile.Get" + operation, itemDoc, audience, terms, issuer),
  };
}

const pairs = [
  pair("names", "names", "Names", "personName-id", "personname-get", title,
    { en: "Select a profile name", es: "Elegir un nombre del perfil", ja: "プロフィールの表示名を選択" },
    { en: "Check a profile name’s visibility", es: "Ver la visibilidad de un nombre del perfil", ja: "表示名の公開範囲を確認" },
    "List the display names on your profile."),
  pair("emails", "emails", "Emails", "itemEmail-id", "itememail-get", { type: text },
    { en: "Select a profile email by type", es: "Elegir un correo del perfil por tipo", ja: "種類でメール項目を選択" },
    { en: "Check a profile email’s visibility", es: "Ver la visibilidad de un correo del perfil", ja: "メール項目の公開範囲を確認" },
    "List email types on your profile. Email addresses are omitted."),
  pair("phones", "phones", "Phones", "itemPhone-id", "itemphone-get", { type: text },
    { en: "Select a profile phone by type", es: "Elegir un teléfono del perfil por tipo", ja: "種類で電話項目を選択" },
    { en: "Check a profile phone’s visibility", es: "Ver la visibilidad de un teléfono del perfil", ja: "電話項目の公開範囲を確認" },
    "List phone types on your profile. Phone numbers are omitted."),
  pair("positions", "positions", "Positions", "workPosition-id", "workposition-get", { detail: { nullable: { jobTitle: text } } },
    { en: "Select a profile job by title", es: "Elegir un cargo del perfil por título", ja: "役職名で職歴を選択" },
    { en: "Check a job’s visibility on my profile", es: "Ver la visibilidad de un cargo del perfil", ja: "職歴の公開範囲を確認" },
    "List job titles on your work profile."),
  pair("education", "educationalActivities", "EducationalActivities", "educationalActivity-id", "educationalactivity-get",
    { institution: { nullable: title } },
    { en: "Select a school on my profile", es: "Elegir un centro educativo del perfil", ja: "学校名で学歴を選択" },
    { en: "Check a school entry’s visibility", es: "Ver la visibilidad de un centro educativo", ja: "学歴の公開範囲を確認" },
    "List the names of educational institutions on your profile."),
  pair("projects", "projects", "Projects", "projectParticipation-id", "projectparticipation-get", title,
    { en: "Select a profile project", es: "Elegir un proyecto del perfil", ja: "プロフィールのプロジェクトを選択" },
    { en: "Check a project’s visibility on my profile", es: "Ver la visibilidad de un proyecto del perfil", ja: "プロジェクトの公開範囲を確認" },
    "List project names on your work profile."),
  pair("certifications", "certifications", "Certifications", "personCertification-id", "personcertification-get", title,
    { en: "Select a certification on my profile", es: "Elegir una certificación del perfil", ja: "プロフィールの認定資格を選択" },
    { en: "Check a certification’s visibility", es: "Ver la visibilidad de una certificación", ja: "認定資格の公開範囲を確認" },
    "List certification names on your work profile."),
  pair("awards", "awards", "Awards", "personAward-id", "personaward-get", title,
    { en: "Select a profile award", es: "Elegir un premio del perfil", ja: "プロフィールの受賞歴を選択" },
    { en: "Check an award’s visibility", es: "Ver la visibilidad de un premio", ja: "受賞歴の公開範囲を確認" },
    "List award names on your work profile."),
  pair("interests", "interests", "Interests", "personInterest-id", "personinterest-get", title,
    { en: "Select an interest on my profile", es: "Elegir un interés del perfil", ja: "プロフィールの興味分野を選択" },
    { en: "Check an interest’s visibility", es: "Ver la visibilidad de un interés", ja: "興味分野の公開範囲を確認" },
    "List the names of interests recorded on your profile."),
  pair("patents", "patents", "Patents", "itemPatent-id", "itempatent-get", title,
    { en: "Select a patent on my profile", es: "Elegir una patente del perfil", ja: "プロフィールの特許を選択" },
    { en: "Check a patent’s visibility on my profile", es: "Ver la visibilidad de una patente del perfil", ja: "特許の公開範囲を確認" },
    "List patent titles on your work profile."),
  pair("publications", "publications", "Publications", "itemPublication-id", "itempublication-get", title,
    { en: "Select a publication on my profile", es: "Elegir una publicación del perfil", ja: "プロフィールの出版物を選択" },
    { en: "Check a publication’s visibility", es: "Ver la visibilidad de una publicación", ja: "出版物の公開範囲を確認" },
    "List publication titles on your work profile."),
  pair("skills", "skills", "Skills", "skillProficiency-id", "skillproficiency-get", title,
    { en: "Select a profile skill", es: "Elegir una aptitud del perfil", ja: "プロフィールのスキルを選択" },
    { en: "Check a skill’s visibility", es: "Ver la visibilidad de una aptitud", ja: "スキルの公開範囲を確認" },
    "List skill names on your work profile."),
  pair("languages", "languages", "Languages", "languageProficiency-id", "languageproficiency-get", title,
    { en: "Select a profile language", es: "Elegir un idioma del perfil", ja: "プロフィールの言語を選択" },
    { en: "Check a language’s visibility", es: "Ver la visibilidad de un idioma", ja: "言語の公開範囲を確認" },
    "List the names of languages on your work profile."),
];

export const profileSelectors: readonly ReadContract[] = pairs.map(p => p.selector);
export const profileVisibility: readonly ReadContract[] = pairs.map(p => p.audience);
