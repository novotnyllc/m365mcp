import { defineRead, type ReadContract } from "../contracts.ts";
import { peopleRoute } from "../shared-people.ts";

const userId = "11111111-1111-4111-8111-111111111111";
const selected = {
  revision: "1", source: "Directory", topic: "people.colleague", sharedResource: "people", example: { userId },
} as const;

export const memberLookup = defineRead({
  op: "people.directory.member", method: "GET", target: "users", version: "v1.0", effect: "read", revision: "1",
  topic: "people.directory", source: "Directory", scope: "User.Read.All", path: "/users",
  operationId: "users.user.ListUser", documentation: "user-list", sharedMember: "people",
  args: { email: "smtp" }, filter: { field: "mail", op: "eq", arg: "email" }, example: { email: "pat@example.invalid" },
  paging: "page", fields: { id: "guid", displayName: "string", mail: "string" },
  produces: { field: "id", kind: "people.member" },
  label: { en: "Verify a colleague for People lookups", es: "Verificar a un colega para consultas de Personas",
    ja: "連絡先の照会に使う組織内メンバーを確認" },
  description: "Verify one active member by exact work email. Microsoft requires permission to read all user profiles. Shared contacts require separate access.",
  terms: "verify colleague member work email verificar miembro correo laboral 同僚 社員 メールアドレス 確認",
});

const profile = { ...selected, source: "Profile" } as const;
const shared = { ...selected, topic: "people.shared", source: "Outlook" } as const;
const folderId = "exampleFolder=";
export const sharedPeopleReads: readonly ReadContract[] = [
  defineRead({
    ...selected, ...peopleRoute("people.colleague.manager"),
    label: { en: "Find a colleague’s manager", es: "Consultar el responsable de un colega", ja: "同僚の直属の上司を確認" },
    description: "Read the immediate manager’s name and email for the selected colleague.",
    terms: "colleague manager supervisor jefe responsable colega 同僚 上司 マネージャー",
  }),
  defineRead({
    ...selected, ...peopleRoute("people.colleague.directReports"),
    label: { en: "List a colleague’s direct reports", es: "Ver quién depende de un colega", ja: "同僚の直属の部下一覧" },
    description: "Read names and email addresses of people who report directly to the selected colleague.",
    terms: "reports to colleague subordinates equipo directo subordinados colega 同僚 部下 直属",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.photo"),
    label: { en: "Check a colleague’s photo size", es: "Ver el tamaño de la foto de un colega", ja: "同僚のプロフィール写真のサイズ" },
    description: "Read the dimensions of the selected colleague’s profile photo.",
    terms: "colleague photo dimensions size foto colega tamaño 同僚 写真 サイズ",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.skills"),
    label: { en: "Check a colleague’s skills", es: "Ver las aptitudes de un colega", ja: "同僚のスキルを確認" },
    description: "Read the skills and proficiency levels on the selected colleague’s work profile.",
    terms: "colleague skills expertise aptitudes habilidades colega 同僚 スキル 専門知識",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.languages"),
    label: { en: "Check a colleague’s languages", es: "Ver los idiomas de un colega", ja: "同僚の使用言語を確認" },
    description: "Read language names and tags on the selected colleague’s work profile.",
    terms: "colleague spoken languages idiomas colega 同僚 言語",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.positions"),
    label: { en: "Check a colleague’s work history", es: "Ver el historial laboral de un colega", ja: "同僚の職歴を確認" },
    description: "Read job titles, employer names and current position flags on the selected colleague’s profile.",
    terms: "colleague roles employers work history cargos empresas colega 同僚 職歴 役職",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.projects"),
    label: { en: "List a colleague’s profile projects", es: "Ver los proyectos del perfil de un colega", ja: "同僚のプロフィールのプロジェクト一覧" },
    description: "Read the project names listed on the selected colleague’s work profile.",
    terms: "colleague projects proyectos colega 同僚 プロジェクト",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.certifications"),
    label: { en: "Check a colleague’s certifications", es: "Ver las certificaciones de un colega", ja: "同僚の認定資格を確認" },
    description: "Read certification names, dates and issuers on the selected colleague’s work profile.",
    terms: "colleague certifications certificates certificaciones colega 同僚 認定資格",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.education"),
    label: { en: "Check a colleague’s education", es: "Ver la formación académica de un colega", ja: "同僚の学歴を確認" },
    description: "Read institution and program names on the selected colleague’s work profile.",
    terms: "colleague education schools studies estudios universidad colega 同僚 学歴 大学",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.publications"),
    label: { en: "List a colleague’s publications", es: "Ver las publicaciones de un colega", ja: "同僚の出版物一覧" },
    description: "Read publication titles, dates and publishers on the selected colleague’s work profile.",
    terms: "colleague publications papers artículos publicaciones colega 同僚 出版物 論文",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.awards"),
    label: { en: "List a colleague’s awards", es: "Ver los premios de un colega", ja: "同僚の受賞歴一覧" },
    description: "Read award names, dates and issuers on the selected colleague’s work profile.",
    terms: "colleague awards honors premios reconocimientos colega 同僚 受賞歴",
  }),
  defineRead({
    ...profile, ...peopleRoute("people.colleague.patents"),
    label: { en: "List a colleague’s patents", es: "Ver las patentes de un colega", ja: "同僚の特許一覧" },
    description: "Read patent titles, pending status and issue dates on the selected colleague’s work profile.",
    terms: "colleague patents filings patentes solicitudes colega 同僚 特許",
  }),
  defineRead({
    ...shared, ...peopleRoute("people.shared.folder"), example: { userId, knownFolder: folderId },
    label: { en: "Verify a shared contact folder", es: "Verificar una carpeta de contactos compartida", ja: "共有連絡先フォルダーを確認" },
    description: "Check access to a known contact folder ID in the selected member’s mailbox. Return only a protected reference.",
    terms: "known shared contact folder delegated carpeta contactos compartida delegada 共有 連絡先 フォルダー 代理",
  }),
  defineRead({
    ...shared, ...peopleRoute("people.shared.contacts"), example: { userId, folderId },
    label: { en: "List contacts in a shared folder", es: "Ver contactos de una carpeta compartida", ja: "共有フォルダーの連絡先一覧" },
    description: "List contact names and companies in the selected member’s verified shared folder.",
    terms: "shared contacts delegated names contactos compartidos delegados 共有 連絡先 一覧",
  }),
  defineRead({
    ...shared, ...peopleRoute("people.shared.contact"), example: { userId, folderId, contactId: "exampleContact=" },
    label: { en: "Read a shared contact", es: "Ver un contacto compartido", ja: "共有連絡先の詳細を確認" },
    description: "Read a shared contact’s name, company, job title, email addresses and business phone numbers.",
    terms: "shared contact email phone contacto compartido correo teléfono 共有連絡先 メール 電話",
  }),
];
