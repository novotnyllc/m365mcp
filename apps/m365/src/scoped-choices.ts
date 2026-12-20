import { registerDirectChoices } from "./direct-choices.ts";
import type { ReadContract } from "@m365mcp/graph/src/contracts.ts";

type Copy = readonly [en: string, es: string, ja: string];
type Series = { title: Copy; scope: string; impact: Copy; section: string; content: readonly string[] };

// Shared section titles do not confer access. A selector must have its own
// reviewed entry and scope even when the returned fields look identical.
const choices = new Map<string, Series>();
function section(key: string, title: Copy) {
  return (scope: string, ids: string[], impact: Copy, content: string[] = []) => {
    for (const id of ids) {
      if (choices.has(id)) throw new Error("Duplicate scoped permission");
      choices.set(id, { title, scope, impact, section: key, content });
    }
  };
}

registerDirectChoices(section);

const queries = new Map([
  ["calendar.availability.suggestions", "/me/findMeetingTimes"],
  ["calendar.availability.selfSuggestions", "/users/{user-id}/findMeetingTimes"],
  ["calendar.availability.selfSchedule", "/users/{user-id}/calendar/getSchedule"],
]);

const refs: Copy = [
  "Items are identified by temporary references.",
  "Se utilizan referencias temporales para identificar los elementos.",
  "項目の識別には一時参照を使います。",
];
const changes: Copy = [
  "Use the page cursor to continue and the change cursor to check again. A change feed may omit intermediate updates.",
  "Usa el cursor de página para continuar y el de cambios para volver a consultar. Pueden faltar cambios intermedios.",
  "ページのカーソルで続きを取得し、変更のカーソルで再確認できます。途中の変更が省略されることがあります。",
];
const markers: Copy = [
  "Temporary markers match entries only within this check and its follow-ups.",
  "Las marcas temporales solo identifican entradas de esta consulta y sus continuaciones.",
  "一時マーカーは今回の確認とその続きの中でのみ同じ項目を識別できます。",
];
const preview: Copy = ["Uses a preview API.", "Usa una API en versión preliminar.", "プレビュー版の API を使います。"];
const broaderPhotos: Copy = [
  "Microsoft requires permission to read photos across the organization.",
  "Microsoft exige permiso para leer fotos de toda la organización.",
  "Microsoft は組織全体の写真の読み取り権限を要求します。",
];
const photo: Copy = [
  "Only an untrusted baseline JPEG up to 10,000 bytes and 1024 × 1024 pixels, without embedded metadata. The connector does not decode it.",
  "Solo JPEG de línea base de hasta 10 000 bytes y 1024 × 1024 píxeles.",
  "最大 10,000 バイト、1,024 × 1,024 ピクセルのベースライン JPEG に限ります。",
];
function localized(parts: Copy[]) {
  return { en: parts.map(p => p[0]).join(" "), es: parts.map(p => p[1]).join(" "), ja: parts.map(p => p[2]).join("") };
}

export function scopedRead({ right, transport, operation }: ReadContract) {
  const choice = choices.get(right.id);
  if (!choice) return;
  const query = queries.get(right.id);
  const readOnly = query ? transport.method === "POST" && transport.path === query : transport.method === "GET";
  if (right.scopes.length !== 1 || choice.scope !== right.scopes[0] || !readOnly ||
      transport.effect !== "read" || transport.scope !== choice.scope) throw new Error("Scoped read authority changed");
  const { title, section, impact, content } = choice;
  const fields = JSON.parse(transport.projection);
  const parts = [impact];
  const image = content.includes("base64") && right.id.startsWith("people.");
  if (fields.id || fields.rosterId) parts.push(refs);
  if (fields.marker) parts.push(markers);
  if (operation.result.includes("deltaCursor")) parts.push(changes);
  if (choice.scope === "ProfilePhoto.Read.All") parts.push(broaderPhotos);
  if (image) parts.push(photo);
  if (transport.version === "beta" && !operation.label.en.endsWith("(preview)")) parts.push(preview);
  return { title: localized([title]), section, impact: localized(parts), separate: true as const, ...(image && { photo: true as const }) };
}

export function scopedContent(id: string) {
  return choices.get(id)?.content;
}

const files = section("files.owner", ["My business drive", "Mi unidad de trabajo", "自分の業務用ドライブ"]);
files("Files.Read", ["files.owner.users.list", "files.owner.drives.metadata"], [
  "See names and types of business drives owned by your signed-in account.",
  "Ver nombres y tipos de unidades empresariales que pertenecen a tu cuenta actual.",
  "サインイン中のアカウントが所有する業務用ドライブの名前と種類を確認します。",
]);
files("Files.Read", ["files.owner.drives.root"], [
  "See only the name and size of the root of the selected business drive.",
  "Ver solo el nombre y el tamaño de la raíz de la unidad de trabajo seleccionada.",
  "選択した業務用ドライブのルートの名前とサイズだけを確認します。",
]);
const driveSources = ["me", "users"].map(source => "files.owner." + source + ".");
const driveItems = (suffix: string) => driveSources.map(prefix => prefix + suffix);
files("Files.Read", driveItems("item"), [
  "See the name and size of one listed file in your business drive.",
  "Ver el nombre y tamaño de un archivo de la lista de tu unidad de trabajo.",
  "業務用ドライブの一覧で選択した 1 ファイルの名前とサイズを確認します。",
]);
files("Files.Read", driveItems("children"), [
  "See names and sizes immediately inside a listed folder of your business drive.",
  "Ver nombres y tamaños de los elementos situados directamente en una carpeta de tu unidad de trabajo.",
  "業務用ドライブの一覧で選択したフォルダー直下の項目名とサイズを確認します。",
]);
files("Files.Read", [...driveItems("versions"), ...driveItems("version"), "files.owner.drives.version"], [
  "See version sizes and modification times of a listed file in your business drive. Earlier contents are excluded.",
  "Ver tamaño y fecha de modificación de las versiones de un archivo de tu unidad de trabajo, sin su contenido anterior.",
  "業務用ドライブの一覧で選んだファイルのバージョンのサイズと更新日時を確認します。以前の内容は含みません。",
]);
files("Files.Read", driveItems("textRange"), [
  "Read up to 8,192 bytes directly from one checked .txt file in your business drive.",
  "Leer directamente hasta 8192 bytes de un archivo .txt verificado en tu unidad de trabajo.",
  "業務用ドライブの確認済み .txt ファイル 1 件から最大 8,192 バイトを直接読み取ります。",
], ["base64"]);
files("Files.Read", [...driveItems("delta"), "files.owner.drives.delta"], [
  "Check names and removals across the selected business drive, including nested items. Use the last entry for each marker.",
  "Ver nombres y eliminaciones en toda la unidad de trabajo elegida, incluidas las subcarpetas. Usa la última entrada de cada marca.",
  "選択した業務用ドライブの下位階層を含む全体で名前と削除を確認します。マーカーごとに最後の記録を使います。",
]);

const photos = section("people.photos", ["Profile and group photos", "Fotos de perfil y de grupos", "プロフィールとグループの写真"]);
const size: Copy = [
  "See dimensions only. Microsoft may return a smaller size than requested.",
  "Ver solo dimensiones. Microsoft puede devolver un tamaño menor del solicitado.",
  "寸法だけを確認します。指定したサイズより小さい場合があります。",
];
photos("User.Read", ["people.profile.sizedPhoto"], size);
photos("ProfilePhoto.Read.All", ["people.colleague.sizedPhoto"], [
  "See only the available dimensions for a verified colleague. The photo may be smaller than requested.",
  "Ver solo las dimensiones de la foto de un colega verificado. Puede ser menor de lo solicitado.",
  "確認済みの同僚の写真の寸法だけを確認します。指定したサイズより小さい場合があります。",
]);
photos("ProfilePhoto.Read.All", ["people.colleague.image"], [
  "Read one verified colleague’s profile photo.", "Leer la foto de perfil de un colega verificado.", "確認済みの同僚 1 人のプロフィール写真を取得します。",
], ["base64"]);
photos("ProfilePhoto.Read.All", ["people.groups.photo", "people.groups.sizes", "people.groups.joinedSizes"], [
  "See only dimensions for one Microsoft 365 group photo. Direct membership is rechecked.",
  "Ver solo las dimensiones disponibles de una foto de grupo de Microsoft 365. Se vuelve a comprobar tu pertenencia directa.",
  "Microsoft 365 グループ 1 件への直接所属を再確認し、写真の寸法だけを取得します。",
]);
photos("ProfilePhoto.Read.All", ["people.groups.sizedPhoto"], [
  "Direct membership is rechecked. The dimensions returned for this group photo may be smaller than requested.",
  "Se comprueba tu pertenencia directa al grupo. Las dimensiones de la foto pueden ser inferiores a las solicitadas.",
  "グループへの直接所属を再確認します。取得する写真の寸法は指定より小さい場合があります。",
]);
photos("ProfilePhoto.Read.All", ["people.groups.image"], [
  "Read one Microsoft 365 group photo after rechecking your direct membership.",
  "Leer la foto de un grupo de Microsoft 365 tras volver a verificar que eres miembro directo.",
  "直接所属を再確認した Microsoft 365 グループ 1 件の写真を取得します。",
], ["base64"]);

const outlook = section("people.personal", ["My Outlook contacts", "Mis contactos de Outlook", "自分の Outlook 連絡先"]);
outlook("Contacts.Read", ["people.contacts.folderNames", "people.contacts.folderName", "people.personal.folder"], [
  "See only top-level contact folder names in your mailbox.",
  "Ver solo nombres de carpetas de contactos de nivel superior de tu buzón.",
  "自分のメールボックスの最上位の連絡先フォルダー名だけを確認します。",
]);
outlook("Contacts.Read", ["people.personal.folders"], [
  "See the names of folders in your mailbox and select one.",
  "Ver los nombres de carpetas de tu buzón y elegir una.",
  "自分のメールボックスの連絡先フォルダー名を確認し、1 件を選択できます。",
]);
outlook("Contacts.Read", ["people.personal.children"], [
  "See only names of immediate subfolders of the chosen contact folder.",
  "Ver solo nombres de subcarpetas directas de la carpeta de contactos elegida.",
  "選択した連絡先フォルダー直下のサブフォルダー名だけを確認します。",
]);
outlook("Contacts.Read", ["people.contacts.categories"], [
  "See names and categories of contacts in one selected folder.",
  "Ver nombres y categorías de contactos en una carpeta seleccionada.",
  "選択したフォルダー 1 件の連絡先名と分類項目を確認します。",
]);
outlook("Contacts.Read", ["people.personal.roles"], [
  "See names and job titles of contacts in one selected folder.",
  "Ver nombres y cargos de contactos en una carpeta seleccionada.",
  "選択したフォルダー 1 件の連絡先名と役職を確認します。",
]);
outlook("Contacts.Read", ["people.personal.contacts", "people.personal.inFolder", "people.personal.childContacts"], [
  "See contact names and modification times in the indicated folder of your mailbox.",
  "Ver nombres y fechas de modificación de contactos en la carpeta indicada de tu buzón.",
  "自分のメールボックスの対象フォルダーにある連絡先の名前と更新日時を確認します。",
]);
outlook("Contacts.Read", ["people.personal.contact", "people.personal.folderContact", "people.personal.childContact"], [
  "See name, company, job title and department for one contact selected from the indicated folder.",
  "Ver nombre, empresa, cargo y departamento de un contacto elegido de la carpeta indicada.",
  "対象フォルダーから選んだ連絡先 1 件の名前、会社、役職、部署を確認します。",
]);
outlook("Contacts.Read", ["people.personal.photo", "people.personal.folderPhoto"], [
  "See only the dimensions of a photo for a contact from your modification-time list.",
  "Ver solo las dimensiones de la foto de un contacto de tu lista por fecha de modificación.",
  "更新日時の一覧から選んだ連絡先の写真の寸法だけを確認します。",
]);
outlook("Contacts.Read", ["people.personal.image", "people.personal.folderImage"], [
  "Read the photo of one contact from your modification-time list.",
  "Leer la foto de un contacto de tu lista por fecha de modificación.",
  "更新日時の一覧から選んだ連絡先 1 件の写真を取得します。",
], ["base64"]);
outlook("Contacts.Read", ["people.personal.lists"], [
  "See names and modification times of your personal distribution lists.",
  "Ver nombres y fechas de modificación de tus listas de distribución personales.",
  "自分の個人用配布リストの名前と更新日時を確認します。",
]);
outlook("Contacts.Read", ["people.personal.list"], [
  "See one personal distribution list’s name and categories. Members are excluded.",
  "Ver el nombre y las categorías de una lista de distribución personal, sin los miembros.",
  "個人用配布リスト 1 件の名前と分類項目を確認します。メンバーは含みません。",
]);
outlook("People.Read", ["people.personal.suggestions"], [
  "See names and companies suggested from your interactions. Suggestions can include groups.",
  "Ver nombres y empresas sugeridos a partir de tus interacciones. Pueden incluir grupos.",
  "自分のやり取りをもとに提案された名前と会社を確認します。グループが含まれる場合があります。",
]);
const contactChanges = section("people.changes", ["Contact changes", "Cambios de contactos", "連絡先の変更"]);
for (const owner of ["people.contacts.", "people.personal."]) {
  contactChanges("Contacts.Read", [owner + "folderChanges"], [
    "See folder names, parent relationships and removals in your mailbox.",
    "Ver nombres de carpetas, relaciones entre ellas y eliminaciones en tu buzón.",
    "自分のメールボックスのフォルダー名、親子関係、削除を確認します。",
  ]);
  contactChanges("Contacts.Read", [owner + "changes"], [
    "See names, companies and removals in one selected contact folder.",
    "Ver nombres, empresas y eliminaciones en una carpeta de contactos seleccionada.",
    "選択した連絡先フォルダー 1 件の名前、会社、削除を確認します。",
  ]);
}

const participants = section("teams.people", ["Team members and chat participants", "Miembros de equipos y participantes de chats", "チームのメンバーとチャットの参加者"]);
participants("TeamMember.Read.All", ["teams.members.select"], [
  "Choose someone by name in a team you joined. Microsoft grants access to team membership across the organization.",
  "Elegir a alguien por nombre en un equipo del que formas parte. Microsoft concede acceso a la pertenencia a equipos de toda la organización.",
  "参加中のチームから名前でメンバーを選びます。Microsoft の権限は組織全体のチームのメンバー情報に及びます。",
]);
participants("TeamMember.Read.All", ["teams.member"], [
  "See the selected member’s name and roles in a team you joined. Microsoft grants access to team membership across the organization.",
  "Ver nombre y roles de un miembro elegido en tu equipo. Microsoft concede acceso a la pertenencia a equipos de toda la organización.",
  "参加中のチームで選択したメンバーの名前と役割を確認します。Microsoft の権限は組織全体のチームのメンバー情報に及びます。",
]);
participants("Team.ReadBasic.All", ["teams.participantTeams"], [
  "See team names and archive status for a verified chat participant in your organization. This can reveal membership in teams you haven’t joined.",
  "Ver los nombres de los equipos de un participante verificado del chat que pertenece a tu organización y saber si están archivados. Puedes descubrir si pertenece a equipos de los que no formas parte.",
  "組織内の確認済みのチャット参加者が所属するチームの名前とアーカイブ状態を確認します。自分が参加していないチームへの所属も分かる場合があります。",
]);
participants("Presence.Read.All", ["teams.participantStatus"], [
  "Check one verified chat participant’s availability and activity through Communications. Microsoft grants access to presence across the organization.",
  "Consultar en Comunicaciones la disponibilidad y la actividad de un participante verificado del chat. Microsoft concede acceso a la presencia de toda la organización.",
  "通信 API で確認済みのチャット参加者 1 人の応答可否と活動状況を確認します。Microsoft の権限は組織全体の在席情報に及びます。",
]);
const chats = section("teams.byUser", ["Chats by signed-in user ID", "Chats por ID de usuario de la sesión", "サインイン中のユーザー ID によるチャット"]);
chats("Chat.ReadBasic", ["teams.userChat"], [
  "See type, creation date and last update for one of your chats.",
  "Ver tipo, fecha de creación y última actualización de uno de tus chats.",
  "参加中のチャット 1 件の種類、作成日、最終更新日時を確認します。",
]);
chats("Chat.ReadBasic", ["teams.userChatMembers"], [
  "Select a participant by name in one of your chats. Guests may appear.",
  "Elegir por nombre a un participante de uno de tus chats. Puede incluir invitados.",
  "参加中のチャットから名前で参加者を選びます。ゲストも含まれる場合があります。",
]);
chats("Chat.ReadBasic", ["teams.userChatMember"], [
  "Check the selected participant’s name and roles in that chat.",
  "Ver nombre y roles del participante elegido en ese chat.",
  "そのチャットで選択した参加者の名前と役割を確認します。",
]);
chats("Chat.Read", ["teams.userMessages"], [
  "See message types and dates in one chat. Microsoft grants access to your chat messages.",
  "Ver tipos y fechas de mensajes en un chat. Microsoft concede acceso a tus mensajes de chat.",
  "チャット 1 件のメッセージの種類と日付を確認します。Microsoft の権限では自分のチャットのメッセージを読み取れます。",
]);
chats("Chat.Read", ["teams.userMessage"], [
  "Read one message’s text, dates, mentions and attachment names and types. Files and links are omitted.",
  "Leer texto, fechas, menciones y nombres y tipos de adjuntos de un mensaje. Se omiten archivos y enlaces.",
  "メッセージ 1 件の本文、日付、メンション、添付ファイルの名前と種類を読みます。ファイル本体とリンクは除外します。",
], ["text", "mentions.mentionText", "attachments.name", "attachments.contentType"]);
chats("Chat.Read", ["teams.userHosted", "teams.userHostedItem"], [
  "Identify inline items in a selected message without downloading media. Microsoft grants access to your chat messages.",
  "Identificar elementos insertados en un mensaje sin descargar contenido multimedia. Microsoft concede acceso a tus mensajes de chat.",
  "選択したメッセージ内の埋め込み項目をメディアの取得なしで確認します。Microsoft の権限では自分のチャットのメッセージを読み取れます。",
]);
const tags = section("teams.channelTags", ["Channel tags", "Etiquetas del canal", "チャネルのタグ"]);
tags("TeamworkTag.Read", ["teams.channelTags", "teams.channelTag"], [
  "See tag names and member counts in a channel hosted by a team you joined. Microsoft grants access to Teams tags and their members.",
  "Ver nombres de etiquetas y número de miembros en un canal de tu equipo. Microsoft concede acceso a etiquetas de Teams y sus miembros.",
  "参加中のチームがホストするチャネルのタグ名と人数を確認します。Microsoft の権限では Teams のタグとメンバーを読み取れます。",
]);
tags("TeamworkTag.Read", ["teams.channelTagMembers", "teams.channelTagMember"], [
  "See names assigned to a selected channel tag in your organization. Microsoft grants access to Teams tags and their members.",
  "Ver los nombres asignados a una etiqueta del canal en tu organización. Microsoft concede acceso a etiquetas de Teams y sus miembros.",
  "選択したチャネルのタグに割り当てられた組織内のメンバー名を確認します。Microsoft の権限では Teams のタグとメンバーを読み取れます。",
]);

const todo = section("tasks.byUser", ["To Do by signed-in user ID", "To Do por ID de usuario de la sesión", "サインイン中のユーザー ID による To Do"]);
todo("Tasks.Read", ["tasks.todo.self.lists", "tasks.todo.self.list"], [
  "Check names, ownership and sharing status of your To Do lists.",
  "Ver nombres, propiedad y estado de uso compartido de tus listas de To Do.",
  "自分の To Do リストの名前、所有状況、共有状態を確認します。",
]);
const listChanges: Copy = [
  "Read changes to list names, ownership and sharing, including removals. Microsoft requires Tasks.ReadWrite, which permits changes. This choice only reads.",
  "Ver cambios en nombres, propiedad y uso compartido de listas, incluidas eliminaciones. Microsoft exige Tasks.ReadWrite, que permite cambios. Esta opción solo lee.",
  "リストの名前、所有状況、共有状態の変更と削除を確認します。Microsoft が要求する Tasks.ReadWrite では変更も可能ですが、この選択では読み取りだけを行います。",
];
todo("Tasks.ReadWrite", ["tasks.todo.self.listDelta"], listChanges);
section("tasks.listChanges", ["To Do list changes", "Cambios en listas de To Do", "To Do リストの変更"])("Tasks.ReadWrite", ["tasks.todo.listDelta"], listChanges);
todo("Tasks.Read", ["tasks.todo.self.tasks"], [
  "See titles, status, priorities and due dates on a selected list, including shared tasks.",
  "Ver títulos, estado, prioridad y vencimiento en la lista elegida, incluidas tareas compartidas.",
  "選択したリストで共有タスクを含むタスクの件名、状態、重要度、期限を確認します。",
]);
todo("Tasks.Read", ["tasks.todo.self.taskDelta"], [
  "Check changes to task titles, status and priority, update times and removals in one list.",
  "Ver cambios de título, estado y prioridad de tareas, fechas de actualización y eliminaciones en una lista.",
  "リスト 1 件のタスクの件名、状態、重要度の変更、更新日時、削除を確認します。",
]);
todo("Tasks.Read", ["tasks.todo.self.task"], [
  "See one task’s title, status, priority, dates and reminder setting.",
  "Ver título, estado, prioridad, fechas y configuración del aviso de una tarea.",
  "タスク 1 件の件名、状態、重要度、日付、通知設定を確認します。",
]);
todo("Tasks.Read", ["tasks.todo.self.checklist"], [
  "Read step labels and completion status on a selected task.",
  "Leer etiquetas y estado de finalización de los pasos de una tarea elegida.",
  "選択したタスクのステップ名と完了状況を読みます。",
], ["displayName"]);
todo("Tasks.Read", ["tasks.todo.self.step"], [
  "Read the selected step’s label, completion status and creation and completion times.",
  "Leer etiqueta, estado y fechas de creación y finalización del paso elegido.",
  "選択したステップの名前、完了状況、作成日時、完了日時を読みます。",
], ["displayName"]);
todo("Tasks.Read", ["tasks.todo.self.references", "tasks.todo.self.reference"], [
  "Read link labels and app names on one task. Destinations stay hidden.",
  "Leer etiquetas de enlaces y nombres de aplicaciones de una tarea. Se ocultan los destinos.",
  "タスク 1 件のリンク名とアプリ名を読みます。リンク先は表示しません。",
], ["displayName"]);
todo("Tasks.Read", ["tasks.todo.self.attachments"], [
  "See attachment names, sizes and types on a task. Contents stay hidden.",
  "Ver nombres, tamaños y tipos de los adjuntos de una tarea. Se oculta el contenido.",
  "タスクの添付ファイルの名前、サイズ、種類を確認します。内容は表示しません。",
]);
todo("Tasks.Read", ["tasks.todo.self.attachment"], [
  "Check one attachment’s name, type, size and modification time without reading its contents.",
  "Ver nombre, tipo, tamaño y fecha de modificación de un adjunto sin leer su contenido.",
  "添付ファイル 1 件の名前、種類、サイズ、更新日時を確認します。内容は読みません。",
]);
todo("Tasks.Read", ["tasks.todo.self.attachmentText"], [
  "Read one UTF-8 plain text attachment up to 4 KiB. Links and markup are rejected.",
  "Leer un adjunto de texto sin formato UTF-8 de hasta 4 KiB. Se rechazan enlaces y marcado.",
  "最大 4 KiB の UTF-8 プレーンテキストの添付ファイル 1 件を読みます。リンクやマークアップは拒否します。",
], ["text"]);

const planner = section("tasks.byUserPlans", ["Planner by signed-in user ID", "Planner por ID de usuario de la sesión", "サインイン中のユーザー ID による Planner"]);
planner("Tasks.Read", ["tasks.planner.self.plans", "tasks.planner.self.recent", "tasks.planner.self.favorites"], [
  "See plan titles and creation dates in the selected Planner list for your account.",
  "Ver títulos y fechas de creación de planes de la lista de Planner elegida en tu cuenta.",
  "自分のアカウントで選択した Planner リストのプラン名と作成日を確認します。",
]);
planner("Tasks.Read", ["tasks.planner.self.assigned"], [
  "See titles, progress and deadlines for tasks assigned to you.",
  "Ver títulos, progreso y vencimientos de tareas asignadas a ti.",
  "自分に割り当てられたタスクの件名、進捗、期限を確認します。",
]);
planner("Tasks.Read", ["tasks.planner.self.myDay"], [
  "See titles, progress, deadlines and selection status for My Day tasks and tasks due today.",
  "Ver títulos, progreso, fechas límite y estado de selección en Mi día de tareas elegidas o que vencen hoy.",
  "「今日の予定」に追加したタスクと本日期限のタスクの件名、進捗、期限、追加状況を確認します。",
]);
planner("Tasks.Read", ["tasks.planner.self.activity"], [
  "Count returned favorites and see access times recorded in the past 24 hours. History may be incomplete.",
  "Contar los favoritos devueltos y ver horas de acceso registradas en las últimas 24 horas. El historial puede estar incompleto.",
  "取得できたお気に入りの件数と過去 24 時間のアクセス記録の時刻を確認します。履歴がすべて含まれるとは限りません。",
]);
planner("Tasks.Read", ["tasks.planner.self.rosterPlans"], [
  "See plan titles and creation dates for rosters you belong to and select a roster.",
  "Ver títulos y fechas de creación de planes de listas de miembros a las que perteneces y elegir una lista.",
  "自分が所属する名簿のプラン名と作成日を確認し、名簿を選択できます。",
]);
const shared = section("tasks.sharedPlans", ["Team and roster plans", "Planes de equipo y de listas de miembros", "チームと名簿のプラン"]);
shared("Tasks.Read", ["tasks.planner.rosterPlans"], [
  "See plan titles and creation dates for the selected roster without seeing member identities.",
  "Ver títulos y fechas de creación de planes de la lista elegida sin identificar a los miembros.",
  "選択した名簿のプラン名と作成日を確認します。メンバーの識別情報は表示しません。",
]);
shared("Tasks.Read", ["tasks.planner.rosterDelta"], [
  "Check for plan title changes and removals tied to one selected roster.",
  "Consultar cambios de títulos y eliminaciones de planes vinculados a la lista de miembros elegida.",
  "選択した名簿に関連付けられたプラン名の変更と削除を確認します。",
]);
shared("Tasks.Read", ["tasks.planner.byOwner"], [
  "Read basic plan names and creation times for a team you joined, after verifying ownership and group.",
  "Ver nombres y fechas de creación de planes básicos de tu equipo tras verificar propiedad y grupo.",
  "所有者とグループを確認した上で、参加中のチームの基本プラン名と作成日時を読みます。",
]);
shared("Tasks.Read", ["tasks.planner.bucketsByPlan"], [
  "See bucket names within the selected basic plan.",
  "Ver nombres de depósitos del plan básico elegido.",
  "選択した基本プラン内のバケット名を確認します。",
]);
shared("Tasks.Read", ["tasks.planner.tasksByPlan"], [
  "See titles, progress and deadlines in one basic plan, including other people’s tasks.",
  "Ver títulos, progreso y vencimientos de un plan básico, incluidas tareas de otras personas.",
  "基本プラン 1 件で他の人のタスクを含む件名、進捗、期限を確認します。",
]);
shared("Tasks.Read", ["tasks.planner.unifiedByGroup"], [
  "Read Unified plan names for the group behind a team you joined.",
  "Leer nombres de planes unificados del grupo asociado a un equipo del que formas parte.",
  "参加中のチームに対応するグループの統合プラン名を読みます。",
]);
shared("Tasks.Read", ["tasks.planner.unifiedByPlan"], [
  "See names and status of tasks in one Unified plan, including other people’s tasks.",
  "Ver nombres y estado de tareas de un plan unificado, incluidas tareas de otras personas.",
  "統合プラン 1 件の他の人のタスクを含むタスク名と状態を確認します。",
]);
shared("Tasks.Read", ["tasks.planner.planTaskDelta"], [
  "Check title, progress and deadline changes and removals in one shared basic plan, including other people’s tasks.",
  "Ver cambios de título, progreso y fechas límite y eliminaciones en un plan básico compartido, incluidas tareas de otras personas.",
  "共有の基本プラン 1 件で他の人のタスクを含む件名、進捗、期限の変更と削除を確認します。",
]);

for (const [key, title] of [
  ["calendar.delta", ["Calendar changes in my mailbox", "Cambios de calendario de mi buzón", "自分のメールボックスの予定表の変更"]],
  ["calendar.selfDelta", ["Calendar changes by signed-in user ID", "Cambios de calendario por ID de usuario de la sesión", "サインイン中のユーザー ID による予定表の変更"]],
] as const) {
  const delta = section(key, title);
  delta("Calendars.ReadBasic", [key + ".calendars"], [
    "Track calendar names, colors and removals in your mailbox.",
    "Consultar nombres, colores y eliminaciones de calendarios del buzón.",
    "自分のメールボックスの予定表の名前、色、削除を確認します。",
  ]);
  delta("Calendars.ReadBasic", [key + ".mailboxEvents"], [
    "Check times and removals of events and series across all calendars in your mailbox. Subjects stay hidden.",
    "Ver horarios y bajas de eventos y series en todos los calendarios de tu buzón. Se ocultan los asuntos.",
    "メールボックス内の全予定表で単発と定期の予定の時刻と削除を確認します。件名は表示しません。",
  ]);
  delta("Calendars.ReadBasic", [key + ".defaultEvents", key + ".namedEvents", key + ".groupedEvents"], [
    "Check times and removals of events and series on this calendar only. Subjects stay hidden.",
    "Ver horarios y bajas de eventos y series solo en este calendario. Se ocultan los asuntos.",
    "この予定表だけで単発と定期の予定の時刻と削除を確認します。件名は表示しません。",
  ]);
  delta("Calendars.ReadBasic", [key + ".view", key + ".namedView"], [
    "Check subjects, times, occurrences, exceptions and cancellations over up to 31 days. A removed event may simply have moved outside that range.",
    "Ver asuntos, horarios, repeticiones, excepciones y cancelaciones de hasta 31 días. Un evento que ya no aparece puede haber pasado a otra fecha.",
    "最大 31 日間の件名、時刻、定期予定の各回と例外、キャンセルを確認します。表示されなくなった予定は期間外に移動した可能性もあります。",
  ], ["subject"]);
}

const calendars = section("calendar.account", ["Calendars by signed-in user ID", "Calendarios por ID de usuario de la sesión", "サインイン中のユーザー ID による予定表"]);
calendars("Calendars.ReadBasic", ["calendar.self.groups", "calendar.self.group"], [
  "See names of calendar groups in your account.",
  "Ver nombres de grupos de calendarios en tu cuenta.",
  "自分のアカウントの予定表グループ名を確認します。",
]);
calendars("Calendars.ReadBasic", ["calendar.self.calendars", "calendar.self.calendar", "calendar.self.groupCalendars", "calendar.self.groupCalendar"], [
  "See names and colors of other calendars you created and can share.",
  "Ver nombres y colores de otros calendarios que has creado y puedes compartir.",
  "自分で作成し共有できる既定以外の予定表の名前と色を確認します。",
]);
calendars("Calendars.ReadBasic", ["calendar.self.primary"], [
  "See the name and color of your default calendar.",
  "Ver nombre y color de tu calendario predeterminado.",
  "自分の既定の予定表の名前と色を確認します。",
]);
calendars("Calendars.ReadBasic", ["calendar.self.view", "calendar.self.default.view", "calendar.self.named.view", "calendar.self.grouped.view"], [
  "Read subjects and times of events, occurrences and exceptions for up to 31 days.",
  "Leer asuntos y horarios de eventos, repeticiones y excepciones de hasta 31 días.",
  "最大 31 日間の単発の予定、定期予定の各回と例外の件名と時刻を読みます。",
], ["subject"]);

for (const [key, title] of [
  ["calendar.mailbox", ["Across my mailbox calendars", "Todos los calendarios de mi buzón", "メールボックスの全予定表"]],
  ["calendar.self.mailbox", ["All calendars by signed-in user ID", "Todos los calendarios por ID de usuario de la sesión", "サインイン中のユーザー ID による全予定表"]],
  ["calendar.self.default", ["My default calendar by user ID", "Mi calendario predeterminado por ID de usuario", "ユーザー ID による自分の既定の予定表"]],
  ["calendar.self.named", ["My other calendar by user ID", "Mi otro calendario por ID de usuario", "ユーザー ID による自分の別の予定表"]],
  ["calendar.self.grouped", ["Calendar in my chosen group by user ID", "Calendario del grupo elegido por ID de usuario", "ユーザー ID で選んだグループの予定表"]],
] as const) {
  const events = section(key, title);
  events("Calendars.ReadBasic", [key + ".events"], [
    "Read subjects and times of single events and recurring series.",
    "Leer asuntos y horarios de eventos individuales y series periódicas.",
    "単発の予定と定期予定の件名と時刻を読みます。",
  ], ["subject"]);
  events("Calendars.ReadBasic", [key + ".event"], [
    "Read the selected event’s subject, times, recurrence, reminders, availability, your response and whether you organize it.",
    "Leer asunto, horarios, periodicidad, avisos, disponibilidad, tu respuesta y si organizas el evento elegido.",
    "選択した予定の件名、時刻、繰り返し、通知、空き状況、自分の応答、主催者かどうかを読みます。",
  ], ["subject"]);
  events("Calendars.ReadBasic", [key + ".instances"], [
    "Read subjects and times of occurrences and exceptions for one series over up to 31 days. Canceled occurrences are omitted.",
    "Leer asuntos y horarios de repeticiones y excepciones de una serie durante hasta 31 días. Se omiten las canceladas.",
    "定期予定 1 件の最大 31 日間の各回と例外の件名と時刻を読みます。キャンセルされた回は除外します。",
  ], ["subject"]);
  events("Calendars.Read", [key + ".attachments"], [
    "See attachment names, types, sizes and inline status on one event. Microsoft allows calendar content access, but this choice excludes attachment contents.",
    "Ver nombres, tipos, tamaños y si los adjuntos están insertados en un evento. Microsoft permite leer el contenido del calendario, pero esta opción excluye el contenido de los adjuntos.",
    "予定 1 件の添付ファイルの名前、種類、サイズ、埋め込みの有無を確認します。Microsoft の権限では予定表の内容も読めますが、この選択では添付ファイルの内容は除外します。",
  ]);
}
