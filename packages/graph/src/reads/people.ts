import { defineRead, type ReadContract } from "../contracts.ts";

const own = {
  revision: "1", method: "GET", effect: "read", version: "v1.0", target: "me", paging: "page", example: { limit: 5 },
} as const;
const contacts = { ...own, source: "Outlook", topic: "people.contacts", scope: "Contacts.Read" } as const;
const reporting = { ...own, source: "Directory", topic: "people.reporting", example: {} } as const;
const profile = { ...own, source: "Profile", topic: "people.profile", scope: "User.Read" } as const;
const text = { nullable: "string" } as const;
const named = { id: "id", displayName: text } as const;
const summary = { ...named, companyName: text } as const;
const addresses = [{ address: text }] as const;
const detail = { ...summary, jobTitle: text, emailAddresses: addresses, businessPhones: [text], mobilePhone: text } as const;
const dimensions = { width: { nullable: "number" }, height: { nullable: "number" } } as const;
const photoLimits = " Only baseline JPEGs up to 10,000 bytes and 1,024 × 1,024 pixels without embedded metadata qualify. The bytes are not decoded. Treat them as untrusted.";
const image = { binary: "photo", paging: "single", fields: { base64: "string", mediaType: "string" },
  documentation: "profilephoto-get" } as const;
const names = { displayName: text, mail: text } as const;
const inFolder = {
  args: { folderId: "id" }, ids: { "contactFolder-id": "folderId" },
  consumes: { folderId: { kind: "people.folder", from: ["people.contacts.folders"] } },
  example: { folderId: "folderA=" },
} as const;
const defaultContact = {
  args: { contactId: "id" }, ids: { "contact-id": "contactId" },
  consumes: { contactId: { kind: "people.contact", from: ["people.contacts.list"] } },
  paging: "single", example: { contactId: "contactA=" },
} as const;
const folderContact = {
  args: { ...inFolder.args, contactId: "id" }, ids: { ...inFolder.ids, ...defaultContact.ids },
  consumes: {
    ...inFolder.consumes,
    contactId: { kind: "people.folderContact", from: ["people.contacts.inFolder"], parents: ["folderId"] },
  },
  paging: "single", example: { ...inFolder.example, ...defaultContact.example },
} as const;

export const reads: readonly ReadContract[] = [
  defineRead({
    ...own, op: "people.directory.lookup", operationId: "users.user.ListUser", documentation: "user-list",
    topic: "people.directory", source: "Directory", target: "users", path: "/users", scope: "User.ReadBasic.All",
    args: { email: "smtp" }, filter: { field: "mail", op: "eq", arg: "email" }, example: { email: "pat@example.invalid" },
    fields: { displayName: text, mail: "string" }, pagingKey: "$skiptoken",
    label: { en: "Find a colleague by email", es: "Buscar a un colega por correo", ja: "メールアドレスで同僚を検索" },
    description: "Check a single work email for matching names. Microsoft requires basic profile access across the organization.",
    terms: "colleague directory email colega directorio correo 同僚 ディレクトリ メール",
  }),
  defineRead({
    ...contacts, op: "people.contacts.list", operationId: "me.ListContacts",
    documentation: "contactfolder-list-contacts", path: "/me/contacts",
    fields: summary, produces: { field: "id", kind: "people.contact" },
    label: { en: "List my contacts", es: "Ver mis contactos", ja: "自分の連絡先一覧" },
    description: "Read names and companies from your default Outlook contacts folder.",
    terms: "address book contacts libreta contactos 連絡先 アドレス帳",
  }),
  defineRead({
    ...contacts, ...defaultContact, op: "people.contacts.get", operationId: "me.GetContacts",
    documentation: "contact-get", path: "/me/contacts/{contact-id}", fields: detail,
    label: { en: "Read a contact", es: "Consultar un contacto", ja: "連絡先の詳細" },
    description: "Read the selected default contact’s name, company, job title, email, work and mobile numbers.",
    terms: "contact email phone contacto correo teléfono メール 電話番号",
  }),
  defineRead({
    ...contacts, ...defaultContact, op: "people.contacts.photo", operationId: "me.contacts.GetPhoto",
    documentation: "profilephoto-get", path: "/me/contacts/{contact-id}/photo", fields: dimensions,
    label: { en: "Check a contact’s photo size", es: "Ver el tamaño de la foto de un contacto", ja: "連絡先の写真サイズ" },
    description: "Read the photo dimensions for one contact from your default folder.",
    terms: "contact photo size foto contacto tamaño 連絡先 写真 サイズ",
  }),
  defineRead({
    ...contacts, customContactFolder: true, version: "beta", op: "people.contacts.folders", operationId: "me.ListContactFolders",
    documentation: "user-list-contactfolders", path: "/me/contactFolders",
    fields: named, produces: { field: "id", kind: "people.folder" },
    label: { en: "List my custom contact folders", es: "Ver mis carpetas de contactos personalizadas", ja: "カスタム連絡先フォルダー一覧" },
    description: "List the names of your custom Outlook contact folders. Excludes the default folder.",
    terms: "contact folders carpetas contactos 連絡先 フォルダー",
  }),
  defineRead({
    ...contacts, ...inFolder, customContactFolder: true, version: "beta", op: "people.contacts.folder", operationId: "me.GetContactFolders",
    documentation: "contactfolder-get", path: "/me/contactFolders/{contactFolder-id}", paging: "single", fields: named,
    label: { en: "Check a custom contact folder", es: "Consultar una carpeta de contactos", ja: "連絡先フォルダーの確認" },
    description: "Check the name of a custom contact folder and verify it remains separate from your default folder.",
    terms: "contact folder name nombre carpeta contactos 連絡先 フォルダー名",
  }),
  defineRead({
    ...contacts, ...inFolder, op: "people.contacts.childFolders", operationId: "me.contactFolders.ListChildFolders",
    documentation: "contactfolder-list-childfolders", path: "/me/contactFolders/{contactFolder-id}/childFolders",
    fields: { displayName: text }, matchArgs: { parentFolderId: "folderId" },
    label: { en: "List contact subfolders", es: "Ver subcarpetas de contactos", ja: "連絡先のサブフォルダー一覧" },
    description: "List the immediate subfolder names in one of your custom contact folders.",
    terms: "contact subfolders subcarpetas contactos 連絡先 サブフォルダー",
  }),
  defineRead({
    ...contacts, ...inFolder, op: "people.contacts.inFolder", operationId: "me.contactFolders.ListContacts",
    documentation: "contactfolder-list-contacts", path: "/me/contactFolders/{contactFolder-id}/contacts",
    fields: summary, matchArgs: { parentFolderId: "folderId" }, produces: { field: "id", kind: "people.folderContact" },
    label: { en: "List contacts in a custom folder", es: "Ver contactos de una carpeta", ja: "フォルダー内の連絡先一覧" },
    description: "Read names and companies in a selected custom contact folder.",
    terms: "contacts in folder contactos carpeta フォルダー内 連絡先",
  }),
  defineRead({
    ...contacts, ...folderContact, op: "people.contacts.folderContact",
    operationId: "v1.0:api/contact-get.md#GET /me/contactfolders/{}/contacts/{}",
    documentation: "contact-get", path: "/me/contactfolders/{contactFolder-id}/contacts/{contact-id}",
    fields: detail, matchArgs: { parentFolderId: "folderId" },
    label: { en: "Read a custom folder contact", es: "Consultar un contacto de una carpeta", ja: "フォルダー内の連絡先の詳細" },
    description: "Read one contact’s name, company, job title, email, work and mobile numbers in a selected custom folder.",
    terms: "folder contact email phone carpeta contacto correo teléfono フォルダー 連絡先 電話",
  }),
  defineRead({
    ...contacts, ...folderContact, op: "people.contacts.folderPhoto",
    operationId: "v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo",
    documentation: "profilephoto-get", path: "/me/contactfolders/{contactFolder-id}/contacts/{contact-id}/photo",
    fields: dimensions,
    label: { en: "Check a folder contact’s photo size", es: "Ver el tamaño de la foto de un contacto de carpeta",
      ja: "フォルダー内の連絡先の写真サイズ" },
    description: "Read a contact’s photo dimensions in a selected custom folder.",
    terms: "folder contact photo foto contacto carpeta フォルダー 連絡先 写真",
  }),
  defineRead({
    ...contacts, topic: "people.lists", op: "people.lists.list", operationId: "me.ListDistributionLists",
    documentation: "user-list-distributionlists", path: "/me/distributionLists",
    fields: named, produces: { field: "id", kind: "people.distributionList" },
    label: { en: "List my distribution lists", es: "Ver mis listas de distribución", ja: "自分の配布リスト一覧" },
    description: "Read the names of your personal Outlook distribution lists.",
    terms: "contact groups distribution lists grupos listas de distribución 連絡先グループ 配布リスト",
  }),
  defineRead({
    ...contacts, topic: "people.lists", op: "people.lists.get", operationId: "me.GetDistributionLists",
    documentation: "distributionlist-get", path: "/me/distributionLists/{distributionList-id}", paging: "single",
    args: { listId: "id" }, ids: { "distributionList-id": "listId" }, example: { listId: "listA=" },
    consumes: { listId: { kind: "people.distributionList", from: ["people.lists.list"] } },
    fields: { ...named, lastModifiedDateTime: text },
    label: { en: "Check a distribution list", es: "Consultar una lista de distribución", ja: "配布リストの確認" },
    description: "Read the selected personal distribution list’s name and last modification time.",
    terms: "distribution list modified lista distribución modificación 配布リスト 更新日時",
  }),
  defineRead({
    ...own, topic: "people.suggestions", source: "People", scope: "People.Read", op: "people.suggestions.list",
    operationId: "me.ListPeople", documentation: "user-list-people", path: "/me/people",
    fields: { displayName: text, companyName: text, jobTitle: text, scoredEmailAddresses: addresses },
    label: { en: "Suggest relevant people", es: "Sugerir personas relevantes", ja: "関連するユーザーの候補" },
    description: "Read names, companies, roles and email addresses suggested from your interactions, including groups.",
    terms: "relevant people suggestions personas sugerencias 関連 ユーザー 候補",
  }),
  defineRead({
    ...reporting, op: "people.reporting.manager", operationId: "me.GetManager", scope: "User.Read.All",
    documentation: "user-list-manager", path: "/me/manager", paging: "single", fields: names,
    label: { en: "Find my manager", es: "Consultar mi responsable", ja: "直属の上司を確認" },
    description: "Read your immediate manager’s name and email. Microsoft requires permission to read all user profiles.",
    terms: "manager supervisor jefe responsable マネージャー 上司",
  }),
  defineRead({
    ...reporting, op: "people.reporting.directReports", operationId: "me.ListDirectReports", scope: "User.ReadBasic.All",
    documentation: "user-list-directreports", path: "/me/directReports", skipTop: true, fields: names,
    label: { en: "List my direct reports", es: "Ver quién depende de mí", ja: "直属の部下一覧" },
    description: "Read names and email for your direct reports. Microsoft requires basic profile access across the organization.",
    terms: "direct reports reporting team subordinados equipo directo 直属 部下",
  }),
  defineRead({
    ...profile, op: "people.profile.photo", operationId: "me.GetPhoto", documentation: "profilephoto-get",
    path: "/me/photo", paging: "single", fields: dimensions, example: {},
    label: { en: "Check my photo size", es: "Ver el tamaño de mi foto", ja: "自分のプロフィール写真のサイズ" },
    description: "Read the dimensions of your profile photo.",
    terms: "my profile photo size mi foto perfil tamaño プロフィール 写真 サイズ",
  }),
  defineRead({
    ...profile, op: "people.profile.sizes", operationId: "me.ListPhotos", documentation: "profilephoto-get",
    path: "/me/photos", fields: dimensions,
    label: { en: "List my photo sizes", es: "Ver los tamaños de mi foto", ja: "自分のプロフィール写真のサイズ一覧" },
    description: "List the available dimensions of your profile photos.",
    terms: "available photo sizes tamaños disponibles foto 写真 利用可能 サイズ",
  }),
  defineRead({
    ...profile, version: "beta", op: "people.profile.skills", operationId: "me.profile.ListSkills",
    documentation: "profile-list-skills", path: "/me/profile/skills", fields: { displayName: text, proficiency: text },
    label: { en: "List my skills", es: "Ver mis aptitudes", ja: "自分のスキル一覧" },
    description: "Read skills and proficiency levels shown on your work profile.",
    terms: "profile skills proficiency habilidades aptitudes nivel スキル 習熟度",
  }),
  defineRead({
    ...profile, version: "beta", op: "people.profile.languages", operationId: "me.profile.ListLanguages",
    documentation: "profile-list-languages", path: "/me/profile/languages", fields: { displayName: text, tag: text },
    label: { en: "List my profile languages", es: "Ver los idiomas de mi perfil", ja: "自分のプロフィールの言語一覧" },
    description: "Read the language names and language tags on your work profile.",
    terms: "profile languages idiomas perfil プロフィール 言語",
  }),
  defineRead({
    ...profile, ...image, op: "people.profile.image", operationId: "me.GetPhotoContent",
    path: "/me/photo/$value", example: {},
    label: { en: "Read my profile photo", es: "Ver mi foto de perfil", ja: "自分のプロフィール写真を取得" },
    description: "Read your profile photo." + photoLimits,
    terms: "profile photo image foto imagen perfil プロフィール 写真 画像",
  }),
  defineRead({
    ...contacts, ...defaultContact, ...image, op: "people.contacts.image", operationId: "me.contacts.GetPhotoContent",
    path: "/me/contacts/{contact-id}/photo/$value",
    label: { en: "Read a contact photo", es: "Ver la foto de un contacto", ja: "連絡先の写真を取得" },
    description: "Read the photo of a selected contact in your default folder." + photoLimits,
    terms: "contact photo image foto imagen contacto 連絡先 写真 画像",
  }),
  defineRead({
    ...contacts, ...folderContact, ...image, op: "people.contacts.folderImage",
    operationId: "v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo/$value",
    path: "/me/contactfolders/{contactFolder-id}/contacts/{contact-id}/photo/$value",
    label: { en: "Read a custom folder contact photo", es: "Ver la foto de un contacto de carpeta personalizada",
      ja: "カスタムフォルダー内の連絡先の写真を取得" },
    description: "Read the photo of a selected contact in a custom contact folder." + photoLimits,
    terms: "folder contact photo image foto imagen carpeta contacto フォルダー 連絡先 写真",
  }),
];
