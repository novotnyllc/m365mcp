import { defineRead, type ReadContract } from "../contracts.ts";
import { personalPeopleSpecs } from "../personal-people.ts";

type Choice = [en: string, es: string, ja: string, description: string];
const jpeg = " Only baseline JPEGs up to 10,000 bytes and 1,024 × 1,024 pixels without embedded metadata qualify. The bytes are not decoded. Treat them as untrusted.";
const track = " Markers correlate changes only while this cursor remains valid. A removal can mean a move.";
const choices: Record<string, Choice> = {
  "people.contacts.folderNames": ["List all my top-level contact folder names", "Ver nombres de mis carpetas de contactos de primer nivel",
    "最上位の連絡先フォルダー名を一覧表示", "Read the names of contact folders at the first level. These names cannot open their contacts."],
  "people.contacts.folderName": ["Read a listed contact folder’s current name", "Consultar el nombre actual de una carpeta de contactos",
    "選択した連絡先フォルダーの現在の名前を確認", "Read the current name of a previously selected custom folder without checking its current folder type."],
  "people.contacts.categories": ["List categories by folder contact", "Ver categorías de los contactos de una carpeta",
    "フォルダーの連絡先ごとに分類項目を一覧表示", "Read names and Outlook categories for contacts in one selected custom folder."],
  "people.personal.folders": ["Select one of my contact folders by name", "Elegir una de mis carpetas de contactos por nombre",
    "連絡先フォルダーを名前で選択", "List first-level folder names and create references usable only to check a name."],
  "people.personal.folder": ["Check a selected contact folder name", "Comprobar el nombre de la carpeta de contactos elegida",
    "指定した連絡先フォルダーの名前を確認", "Check a first-level folder name using a name-only reference. This does not open its contacts."],
  "people.personal.contacts": ["List modification times for my default contacts", "Ver cuándo se modificaron mis contactos predeterminados",
    "既定の連絡先の更新日時を一覧表示", "List names and last modification times and select a contact from your default folder."],
  "people.personal.contact": ["Read a default contact’s work details", "Consultar datos laborales de un contacto predeterminado",
    "既定の連絡先の勤務先情報を確認", "Read the name, company, job title and department of one default contact."],
  "people.personal.photo": ["Check photo dimensions for a recently listed contact", "Ver las dimensiones de la foto de un contacto de la lista de cambios",
    "更新日時一覧で選んだ連絡先の写真サイズを確認", "Check photo dimensions for one default contact selected from the modification-time list."],
  "people.personal.image": ["Read a listed default contact’s photo", "Ver la foto de un contacto de la lista predeterminada",
    "更新日時一覧から既定の連絡先の写真を取得", "Read one photo from the default contact modification-time list." + jpeg],
  "people.personal.inFolder": ["List modification times in a contact folder", "Ver fechas de modificación de contactos en una carpeta",
    "フォルダー内の連絡先の更新日時を一覧表示", "List names and last modification times in one custom folder and select a contact."],
  "people.personal.roles": ["List job titles in a contact folder", "Ver cargos de los contactos de una carpeta",
    "フォルダー内の連絡先の役職を一覧表示", "Read names and job titles for contacts in one selected custom folder."],
  "people.personal.folderContact": ["Read a folder contact’s work details", "Ver datos laborales de un contacto de una carpeta",
    "フォルダー内の連絡先の勤務先情報を確認", "Read the name, company, job title and department of one contact in a custom folder."],
  "people.personal.folderPhoto": ["Check photo dimensions from the folder modification list", "Ver el tamaño de una foto desde la lista de cambios de la carpeta",
    "フォルダーの更新日時一覧で選んだ連絡先の写真サイズを確認", "Check photo dimensions for one contact from a custom folder’s modification-time list."],
  "people.personal.folderImage": ["Read a photo from the folder modification list", "Ver una foto desde la lista de cambios de la carpeta",
    "フォルダーの更新日時一覧から連絡先の写真を取得", "Read one contact photo from a custom folder’s modification-time list." + jpeg],
  "people.personal.children": ["Select a contact subfolder", "Seleccionar una subcarpeta de contactos",
    "連絡先のサブフォルダーを選択", "List immediate child folder names and select one under the chosen custom folder."],
  "people.personal.childContacts": ["List contacts inside a subfolder", "Ver contactos de una subcarpeta",
    "サブフォルダーの連絡先を一覧表示", "List names and modification times and select a contact in one immediate subfolder."],
  "people.personal.childContact": ["Read a subfolder contact’s work details", "Ver datos laborales de un contacto de una subcarpeta",
    "サブフォルダーの連絡先の勤務先情報を確認", "Read one subfolder contact’s name, company, job title and department."],
  "people.contacts.childCompanies": ["List companies in a contact subfolder", "Ver empresas de los contactos de una subcarpeta",
    "連絡先サブフォルダーの会社名を一覧表示", "Read names and companies in one immediate subfolder and select one contact."],
  "people.contacts.childCategories": ["Check a subfolder contact’s categories", "Ver categorías de un contacto de una subcarpeta",
    "サブフォルダーの連絡先の分類項目を確認", "Read the name and Outlook categories of one contact from the subfolder company list."],
  "people.personal.lists": ["List modification times for my distribution lists", "Ver fechas de modificación de mis listas de distribución",
    "個人用配布リストの更新日時を一覧表示", "Read names and last modification times of your personal distribution lists and select a list."],
  "people.personal.list": ["Check a distribution list’s categories", "Ver categorías de una lista de distribución",
    "個人用配布リストの分類項目を確認", "Read a selected personal distribution list’s name and categories without reading membership."],
  "people.personal.suggestions": ["List names and companies suggested for me", "Ver nombres y empresas que se me sugieren",
    "おすすめのユーザーの名前と会社を一覧表示", "Read only names and companies suggested from your own interactions. Suggestions can include groups."],
  "people.contacts.folderChanges": ["Track my contact folder changes", "Seguir cambios de mis carpetas de contactos",
    "連絡先フォルダーの変更を追跡", "Track folder names, parent relationships and removals in your mailbox." + track],
  "people.contacts.changes": ["Track contact changes in one custom folder", "Seguir cambios de contactos en una carpeta personalizada",
    "カスタムフォルダーの連絡先の変更を追跡", "Track names, companies and removals in one selected contact folder." + track],
  "people.personal.folderChanges": ["Track contact folders for my signed-in profile", "Seguir cambios de carpetas de contactos de mi perfil actual",
    "自分のプロフィールで連絡先フォルダーの変更を追跡", "Track folder names, parent relationships and removals using your own profile only." + track],
  "people.personal.changes": ["Track contacts in my profile’s selected folder", "Seguir cambios de contactos en la carpeta elegida de mi perfil",
    "自分のプロフィールで選択したフォルダーの連絡先の変更を追跡", "Track names, companies and removals for your selected personal folder only." + track],
};

export const personalPeopleReads: readonly ReadContract[] = personalPeopleSpecs().map(spec => {
  const choice = choices[spec.op];
  if (!choice) throw new Error("Missing personal People labels");
  const [en, es, ja, description] = choice;
  const example = "args" in spec ? Object.fromEntries(Object.keys(spec.args).map(key => [key, key + "Example="])) : {};
  const source = spec.scope === "People.Read" ? "People" : "Outlook";
  const label = spec.target === "users" ?
    { en: en + " (signed-in user ID)", es: es + " (id. del usuario actual)", ja: ja + "（サインイン中のユーザー ID）" } : { en, es, ja };
  return defineRead({ ...spec, source, label, description, example, terms: [en, es, ja].join(" ") });
});
