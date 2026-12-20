type Copy = readonly [en: string, es: string, ja: string];
type Section = (key: string, title: Copy) =>
  (scope: string, ids: string[], impact: Copy, content?: string[]) => void;

function join(a: Copy, b: Copy): Copy {
  return [a[0] + " " + b[0], a[1] + " " + b[1], a[2] + b[2]];
}

const exchange: Copy = [
  "Send 1–5 supplied email addresses to Microsoft. Exchange sharing rules determine availability, including for addresses outside your organization.",
  "Enviar de 1 a 5 direcciones de correo indicadas a Microsoft. Las reglas de uso compartido de Exchange determinan qué disponibilidad se muestra, incluso para direcciones externas.",
  "指定した 1～5 件のメールアドレスを Microsoft に送ります。組織外のアドレスも含め、空き時間の公開範囲は Exchange の共有設定に従います。",
];
export const scheduleImpact = join(exchange, [
  "See each address and its half-hour availability for up to 31 days. No event details or invitations.",
  "Ver cada dirección y su disponibilidad cada media hora durante un máximo de 31 días. Sin detalles de eventos ni invitaciones.",
  "各アドレスと最大 31 日間の 30 分ごとの空き状況を確認します。予定の詳細は返さず、招待もしません。",
]);

// A shared section is only a heading. A separate right is required for each
// selector, detail request, content read and change feed.
export function registerDirectChoices(section: Section) {
  const mail = section("mail.messageDetails", ["Message details", "Detalles de mensajes", "メッセージの詳細"]);
  mail("Mail.Read.Shared", ["mail.shared.preview"], [
    "Read a non-draft message in another member’s delegated Inbox. See the subject, From and sender addresses, receipt time and up to 255 characters of text. Microsoft grants broader access to shared mail.",
    "Leer un mensaje que no sea borrador en la bandeja de entrada delegada de otro miembro. Ver asunto, direcciones de origen y remitente, hora de recepción y hasta 255 caracteres. Microsoft concede acceso más amplio al correo compartido.",
    "他のメンバーから委任された受信トレイで下書き以外の 1 通の件名、差出人と送信者のアドレス、受信日時、本文の先頭最大 255 文字を読みます。Microsoft の権限は共有メールのより広い範囲に及びます。",
  ], ["subject", "bodyPreview", "from.emailAddress.address", "sender.emailAddress.address"]);
  mail("Mail.Read", ["mail.attachments.folderDetail"], [
    "Check one attachment in the chosen folder and message. See name, type, size, inline status and modification time without downloading its contents.",
    "Ver nombre, tipo, tamaño, estado de inserción y fecha de modificación de un adjunto del mensaje y carpeta elegidos, sin descargar su contenido.",
    "選択したフォルダーとメッセージ内の添付ファイル 1 件の名前、種類、サイズ、埋め込みの有無、更新日時を確認します。内容は取得しません。",
  ]);

  const siteAccess: Copy = [
    "Microsoft grants read access across sites. This choice is limited to a verified site.",
    "Microsoft permite leer datos de todos los sitios. Esta opción se limita a un sitio verificado.",
    "Microsoft の読み取り権限はサイト全体に及びますが、ここでは確認済みの 1 サイトに限ります。",
  ];
  const site = section("sharepoint.listDetails", ["Operations and list details", "Operaciones y detalles de listas", "操作とリストの詳細"]);
  site("Sites.Read.All", ["sharepoint.sites.operations", "sharepoint.sites.operation", "sharepoint.lists.operations", "sharepoint.lists.operation"], join([
    "Check status, type, progress and dates of operations. Results, error details and links stay hidden.",
    "Consultar estado, tipo, progreso y fechas de operaciones. Se ocultan resultados, detalles de errores y enlaces.",
    "操作の状態、種類、進捗、日時を確認します。結果、エラーの詳細、リンクは表示しません。",
  ], siteAccess));
  site("Sites.Read.All", ["sharepoint.columns.siteFormat", "sharepoint.columns.listFormat"], join([
    "See the selected column’s names and number, date or currency settings. No list item values are returned.",
    "Ver los nombres y la configuración numérica, de fecha o de moneda de la columna elegida. Se omiten los valores de los elementos.",
    "選択した列の名前と数値、日付、通貨の設定を確認します。リスト項目の値は返しません。",
  ], siteAccess));
  site("Sites.Read.All", ["sharepoint.items.titles"], join([
    "Read titles and modification dates of items in one list. Other columns are omitted.",
    "Leer títulos y fechas de modificación de elementos de una lista. Se omiten las demás columnas.",
    "選択したリストの項目のタイトルと更新日時を読みます。ほかの列は除外します。",
  ], siteAccess), ["fields.Title"]);
  site("Sites.Read.All", ["sharepoint.versions.title"], join([
    "Read the title and modification date of one earlier version. This can reveal text that has since been changed or removed.",
    "Leer título y fecha de modificación de una versión anterior. Puede revelar texto modificado o eliminado después.",
    "以前のバージョン 1 件のタイトルと更新日時を読みます。現在は変更または削除されたテキストが含まれる場合があります。",
  ], siteAccess), ["fields.Title"]);
  const parts = section("sharepoint.partPlacement", ["Page layout and web parts", "Diseño de página y elementos web", "ページのレイアウトと Web パーツ"]);
  parts("Sites.Read.All", ["sharepoint.pages.verticalPartsAt", "sharepoint.pages.columnPartsAt"], join([
    "See web part types at the selected position, plus titles and data versions when available. Page text and settings are omitted.",
    "Ver tipos de elementos web en la posición elegida y, si están disponibles, títulos y versiones de datos. Se omiten texto y configuración de la página.",
    "選択した位置にある Web パーツの種類と、取得できる場合はタイトルとデータのバージョンを確認します。ページ本文と設定は除外します。",
  ], siteAccess), ["data.title", "data.dataVersion"]);
  parts("Sites.Read.All", ["sharepoint.pages.verticalPartAtIndex", "sharepoint.pages.columnPartAtIndex"], join([
    "Verify one listed web part at its SharePoint index (0–9). See its index and type, plus the title and data version when available.",
    "Verificar un elemento web de la lista por su índice de SharePoint (0–9). Ver índice y tipo y, si están disponibles, título y versión de datos.",
    "一覧から選んだ Web パーツを SharePoint の位置番号（0～9）で照合し、位置番号と種類、取得できる場合はタイトルとデータのバージョンを確認します。",
  ], siteAccess), ["data.title", "data.dataVersion"]);
  parts("Sites.Read.All", ["sharepoint.pages.verticalPositionAtIndex", "sharepoint.pages.columnPositionAtIndex"], join([
    "Confirm the selected part’s index and placement. No page text or settings are returned.",
    "Confirmar índice y ubicación del elemento elegido. No se devuelven texto ni configuración de la página.",
    "選択した Web パーツの位置番号と配置を確認します。ページ本文と設定は返しません。",
  ], siteAccess));

  const roster = section("teams.channelAccess", ["Who can access a channel", "Quién tiene acceso al canal", "チャネルにアクセスできるユーザー"]);
  const membership: Copy = [
    "Access may come from another organization or a team sharing the channel. Microsoft grants access to channel membership across the organization.",
    "El acceso puede proceder de otra organización o de un equipo que comparte el canal. Microsoft permite leer la pertenencia a canales en toda la organización.",
    "別の組織や共有先チームを通じたアクセスも含まれます。Microsoft の権限は組織全体のチャネルのメンバー情報に及びます。",
  ];
  roster("ChannelMember.Read.All", ["teams.accessMembers"], join([
    "See names of people with access to a channel hosted by a team you joined.",
    "Ver nombres de personas con acceso a un canal alojado en tu equipo.",
    "参加中のチームがホストするチャネルにアクセスできる人の名前を確認します。",
  ], membership));
  roster("ChannelMember.Read.All", ["teams.accessMember"], join([
    "Check one listed person’s name and roles in the same channel.",
    "Consultar nombre y roles de una persona de la lista en el mismo canal.",
    "一覧で選択した 1 人の名前とそのチャネルでの役割を確認します。",
  ], membership));

  for (const [origin, title, where] of [
    ["shared", ["My group’s default library", "Biblioteca predeterminada de mi grupo", "自分のグループの既定ライブラリ"],
      ["Direct group membership is rechecked.", "Se comprueba de nuevo tu pertenencia directa al grupo.", "グループへの直接所属を再確認します。"]],
    ["sharepoint", ["Site’s default library", "Biblioteca predeterminada del sitio", "サイトの既定ライブラリ"],
      ["Only the selected SharePoint site’s default library is in scope.", "Solo se consulta la biblioteca predeterminada del sitio de SharePoint elegido.", "選択した SharePoint サイトの既定ライブラリだけが対象です。"]],
  ] as const) {
    const base = "files." + origin + ".default.";
    const library = section(base + "details", title);
    library("Files.Read", [base + "children"], join([
      "See names, sizes, folder counts and modification times directly inside one selected folder. No file contents or sharing links.",
      "Ver nombres, tamaños, recuentos de carpetas y fechas de modificación dentro de una sola carpeta. Se omiten contenido de archivos y enlaces para compartir.",
      "選択したフォルダー直下の項目の名前、サイズ、フォルダー内の件数、更新日時を確認します。ファイルの内容や共有リンクは含みません。",
    ], where));
    library("Files.Read", [base + "get"], join([
      "See one selected item’s name, size, dates and folder count if present. No contents or sharing links.",
      "Ver nombre, tamaño, fechas y, si procede, número de elementos de la carpeta elegida. Se omiten contenido y enlaces para compartir.",
      "選択した項目 1 件の名前、サイズ、日時、フォルダーの場合は件数を確認します。内容や共有リンクは含みません。",
    ], where));
    library("Files.Read", [base + "versions", base + "version"], join([
      "See version sizes and modification dates for one verified file. No editor names or file contents.",
      "Ver tamaños y fechas de modificación de versiones de un archivo verificado, sin autores ni contenido.",
      "確認済みの 1 ファイルのバージョンごとのサイズと更新日時を確認します。編集者名や内容は含みません。",
    ], where));
    library("Files.Read", [base + "delta"], join([
      "Track names and removals across this entire library, including nested folders. Use the last entry for each marker.",
      "Consultar nombres y eliminaciones de toda esta biblioteca, incluidas las subcarpetas. Usa la última entrada de cada marca.",
      "サブフォルダーを含むこのライブラリ全体で名前と削除を確認します。同じマーカーの最後の項目を使います。",
    ], where));
  }

  for (const [origin, title, where] of [
    ["groups", ["OneNote pages in my group", "Páginas de OneNote de mi grupo", "自分のグループの OneNote ページ"],
      ["Direct group membership is rechecked.", "Se comprueba de nuevo tu pertenencia directa al grupo.", "グループへの直接所属を再確認します。"]],
    ["sites", ["OneNote pages on my site", "Páginas de OneNote del sitio", "サイトの OneNote ページ"],
      ["Only the verified SharePoint site in your organization is in scope.", "Solo se consulta el sitio de SharePoint verificado de tu organización.", "組織内の確認済み SharePoint サイトだけが対象です。"]],
  ] as const) {
    const notes = section("onenote." + origin + ".content", title);
    const scope = join(where, [
      "Microsoft grants read access to all notebooks you can access.",
      "Microsoft permite leer todos los blocs de notas a los que tienes acceso.",
      "Microsoft の権限ではアクセス可能な全ノートブックを読み取れます。",
    ]);
    notes("Notes.Read.All", ["onenote." + origin + ".text"], join([
      "Read up to 4,096 characters of plain text on one selected page, excluding links and media.",
      "Leer hasta 4096 caracteres de texto sin formato de una página elegida, sin enlaces ni contenido multimedia.",
      "選択した 1 ページからリンクとメディアを除くプレーンテキストを最大 4,096 文字読みます。",
    ], scope), ["text"]);
    notes("Notes.Read.All", ["onenote." + origin + ".resource"], join([
      "Read one of the first ten attachments or images on the selected page. Plain text up to 4,096 bytes or an undecoded JPEG up to 10,000 bytes. Images may contain embedded metadata.",
      "Leer uno de los diez primeros adjuntos o imágenes de la página elegida. Texto de hasta 4096 bytes o JPEG sin decodificar de hasta 10 000 bytes. Las imágenes pueden incluir metadatos.",
      "選択したページの先頭 10 件の添付ファイルや画像から 1 件を読みます。テキストは最大 4,096 バイト、デコードしない JPEG は最大 10,000 バイトです。画像にメタデータが含まれる場合があります。",
    ], scope), ["text", "base64"]);
  }

  const board = section("tasks.board", ["Planner board ordering", "Orden del panel de Planner", "Planner ボードの並べ替え"]);
  board("Tasks.Read", ["tasks.planner.bucketOrder", "tasks.planner.progressOrder"], [
    "Check whether a selected basic task has a position in this view. Its rank stays hidden.",
    "Consultar si una tarea básica tiene una posición en esta vista. Se oculta el orden exacto.",
    "選択した基本タスクにこのビューで順序が設定されているかを確認します。実際の順位は表示しません。",
  ]);
  board("Tasks.Read", ["tasks.planner.assignmentOrder"], [
    "Check whether a task has an unassigned position and count custom assignee positions. Names and ranks stay hidden.",
    "Ver si hay una posición sin asignar y contar posiciones personalizadas por responsable. No se muestran nombres ni posiciones exactas.",
    "担当者なしの場合の順序設定の有無と担当者別設定の件数を確認します。名前と順位は表示しません。",
  ]);

  const contacts = section("people.child", ["Contacts in a subfolder", "Contactos de una subcarpeta", "サブフォルダー内の連絡先"]);
  contacts("Contacts.Read", ["people.contacts.childCompanies"], [
    "See names and companies in one selected contact subfolder in your mailbox and choose a contact.",
    "Ver nombres y empresas de una subcarpeta de contactos elegida en tu buzón y seleccionar un contacto.",
    "自分のメールボックスで選択した 1 つのサブフォルダー内の連絡先名と会社名を確認し、連絡先を選択できます。",
  ]);
  contacts("Contacts.Read", ["people.contacts.childCategories"], [
    "See the selected contact’s name and Outlook categories in that subfolder.",
    "Ver el nombre y las categorías de Outlook del contacto elegido en esa subcarpeta.",
    "そのサブフォルダーで選択した連絡先 1 件の名前と Outlook の分類項目を確認します。",
  ], ["categories"]);
  const summaries = section("people.summaries", ["Profile summaries", "Resúmenes de perfil", "プロフィールの概要"]);
  summaries("User.Read", ["people.profile.summary"], [
    "Read up to ten display names and ten skills from your own profile. Larger or incomplete summaries are withheld.",
    "Leer hasta diez nombres visibles y diez aptitudes de tu perfil. Se omiten los resúmenes más largos o incompletos.",
    "自分のプロフィールから表示名とスキルを各 10 件まで読みます。上限を超える場合や不完全な場合は返しません。",
  ], ["names.displayName", "skills.displayName"]);
  const audience: Copy = [
    "Only entries visible to your organization or everyone for one verified colleague. Microsoft grants broader access to directory profiles.",
    "Solo registros de un colega verificado visibles para tu organización o para todos. Microsoft concede acceso más amplio a los perfiles del directorio.",
    "確認済みの同僚 1 人について、組織内または全員に公開されている項目だけが対象です。Microsoft の権限ではディレクトリのプロフィールをより広く読み取れます。",
  ];
  summaries("User.Read.All", ["people.colleague.summary"], join([
    "Read up to ten display names and ten skills. Larger or incomplete summaries are withheld.",
    "Leer hasta diez nombres visibles y diez aptitudes. Se omiten los resúmenes más largos o incompletos.",
    "表示名とスキルを各 10 件まで読みます。上限を超える場合や不完全な場合は返しません。",
  ], audience), ["names.displayName", "skills.displayName"]);
  const professional = section("people.colleagueExperience", ["Colleague’s experience", "Experiencia de un colega", "同僚の経歴"]);
  const profile = section("people.colleagueEntries", ["Colleague’s profile entries", "Datos del perfil de un colega", "同僚のプロフィール項目"]);
  const facet = (register: ReturnType<Section>, key: string, names: Copy, details: Copy,
    selectFields: string[] = ["displayName"], detailFields: string[] = []) => {
    const base = "people.colleague." + key;
    register("User.Read.All", [base + ".select"], join([
      "Choose an entry by " + names[0] + ". Details need separate permission.",
      "Elegir un registro por " + names[1] + ". Los detalles requieren permiso aparte.",
      names[2] + "で項目を選びます。詳細の確認には別の権限が必要です。",
    ], audience), selectFields);
    register("User.Read.All", [base + ".detail"], join([
      "For the chosen entry, see " + details[0] + ".",
      "En el registro elegido, ver " + details[1] + ".",
      "選択した項目の" + details[2] + "を確認します。",
    ], audience), detailFields);
  };
  facet(professional, "skills", ["skill name", "nombre de aptitud", "スキル名"],
    ["proficiency and collaboration tags", "nivel y etiquetas de colaboración", "習熟度と連携タグ"], ["displayName"], ["collaborationTags"]);
  facet(professional, "projects", ["project name", "nombre del proyecto", "プロジェクト名"],
    ["collaboration tags", "etiquetas de colaboración", "連携タグ"], ["displayName"], ["collaborationTags"]);
  facet(professional, "interests", ["interest name", "nombre del interés", "関心事項の名前"],
    ["collaboration tags", "etiquetas de colaboración", "連携タグ"], ["displayName"], ["collaborationTags"]);
  facet(professional, "languages", ["language", "idioma", "言語"],
    ["speaking, writing and reading levels", "niveles de expresión oral, escritura y lectura", "会話、作文、読解の習熟度"]);
  facet(professional, "positions", ["job title", "cargo", "役職名"],
    ["start and end months and current status", "mes de inicio y fin y estado actual", "開始と終了の年月、在職状況"], ["detail.jobTitle"]);
  facet(professional, "education", ["school name", "nombre del centro educativo", "学校名"],
    ["completion month and year", "mes y año de finalización", "修了年月"], ["institution.displayName"]);
  facet(professional, "certifications", ["certification name", "nombre de certificación", "資格名"],
    ["issuer, start and expiration dates", "entidad emisora, fechas de inicio y vencimiento", "発行機関、開始日、有効期限"], ["displayName"], ["issuingAuthority"]);
  facet(professional, "awards", ["award name", "nombre del premio", "受賞名"],
    ["awarding body, award date and last update", "entidad, fecha de concesión y última actualización", "授与機関、受賞日、最終更新日時"], ["displayName"], ["issuingAuthority"]);
  facet(professional, "patents", ["patent title", "título de patente", "特許名"],
    ["issuer, issue date and pending status", "autoridad, fecha de concesión y estado de tramitación", "発行機関、発行日、申請状況"], ["displayName"], ["issuingAuthority"]);
  facet(professional, "publications", ["publication title", "título de la publicación", "出版物の題名"],
    ["publisher, publication date and last update", "editorial, fecha de publicación y última actualización", "出版社、発行日、最終更新日時"], ["displayName"], ["publisher"]);
  facet(profile, "names", ["display name", "nombre visible", "表示名"],
    ["language and last update", "idioma y última actualización", "言語と最終更新日時"]);
  facet(profile, "account", ["preferred language and region code", "idioma y región preferidos", "優先言語と地域のコード"],
    ["preferred language and region code and last update", "idioma, región y última actualización", "優先言語と地域のコード、最終更新日時"], []);
  facet(profile, "emails", ["work email type only, without addresses", "tipo de correo laboral, sin direcciones", "アドレスを含まない勤務先メールの種類"],
    ["work email type and last update, without the address", "tipo de correo laboral y última actualización, sin la dirección", "勤務先メールの種類と最終更新日時（アドレスを除く）"], []);
  facet(profile, "phones", ["business phone or fax type only, without numbers", "tipo de teléfono o fax laboral, sin números", "番号を含まない勤務先電話やファクスの種類"],
    ["business phone or fax type and last update, without the number", "tipo de teléfono o fax y última actualización, sin el número", "勤務先電話やファクスの種類と最終更新日時（番号を除く）"], []);
  facet(profile, "addresses", ["business address type and country or region, without street addresses", "tipo de dirección laboral y país o región, sin la calle", "番地などを含まない勤務先住所の種類と国または地域"],
    ["business address type, country or region and last update", "tipo de dirección laboral, país o región y última actualización", "勤務先住所の種類、国または地域、最終更新日時"], []);
  facet(profile, "webAccounts", ["service name, without usernames or links", "nombre del servicio, sin usuarios ni enlaces", "ユーザー名やリンクを含まないサービス名"],
    ["service name and last update", "nombre del servicio y última actualización", "サービス名と最終更新日時"], ["service.name"], ["service.name"]);
  facet(profile, "websites", ["website name, without links", "nombre del sitio web, sin enlaces", "リンクを含まないウェブサイト名"],
    ["website name and last update", "nombre del sitio web y última actualización", "ウェブサイト名と最終更新日時"], ["displayName"], ["displayName"]);

  const availability = section("calendar.freeTime", ["Find free time", "Buscar tiempo libre", "空き時間の検索"]);
  availability("Calendars.Read.Shared", ["calendar.availability.suggestions", "calendar.availability.selfSuggestions"], join(exchange, [
    "Find up to five 30-minute work slots when everyone is free within 31 days. Microsoft grants broader shared calendar access. No events or invitations are created.",
    "Buscar hasta cinco franjas laborales de 30 minutos libres para todos en un máximo de 31 días. Microsoft permite leer calendarios compartidos. Sin crear eventos ni invitaciones.",
    "最大 31 日間で全員が空いている勤務時間内の 30 分枠を最大 5 件探します。Microsoft の権限では共有予定表も読み取れます。予定の作成や招待は行いません。",
  ]));
  availability("Calendars.ReadBasic", ["calendar.availability.selfSchedule"], scheduleImpact);
  const permissions = section("calendar.readRoles", ["Who can access my calendars", "Quién tiene acceso a mis calendarios", "自分の予定表にアクセスできる人"]);
  const ownerOnly: Copy = [
    "Microsoft checks calendar ownership and returns permissions only to the owner. Display names may include email addresses. Access is never changed.",
    "Microsoft comprueba la titularidad del calendario y solo muestra los permisos a su propietario. Los nombres pueden contener direcciones de correo. No se cambia el acceso.",
    "予定表の所有者かどうかは Microsoft が確認し、所有者にだけ権限を表示します。表示名にメールアドレスが含まれる場合があります。アクセス権は変更しません。",
  ];
  permissions("Calendars.ReadBasic", ["calendar.self.permissions", "calendar.self.eventPermissions"], join([
    "List recipients’ and delegates’ display names, roles and whether they are in your organization.",
    "Ver nombres visibles y roles de destinatarios y delegados y si pertenecen a tu organización.",
    "共有相手と代理人の表示名、役割、組織内かどうかを確認します。",
  ], ownerOnly), ["emailAddress.name"]);
  permissions("Calendars.ReadBasic", ["calendar.self.permission", "calendar.self.eventPermission"], join([
    "Check one listed name, current and available roles, organization status and whether access can be removed.",
    "Ver un nombre de la lista, roles actuales y disponibles, pertenencia a la organización y si se puede quitar el acceso.",
    "一覧の 1 人の名前、現在と選択可能な役割、組織内かどうか、アクセスを解除できるかを確認します。",
  ], ownerOnly), ["emailAddress.name"]);
  const outlook = section("calendar.mailboxTimes", ["My mailbox events and reminders", "Eventos y avisos de mi buzón", "自分のメールボックスの予定と通知"]);
  outlook("Calendars.ReadBasic", ["calendar.mailbox.reminders", "calendar.self.reminders"], [
    "Read subjects, event times and reminder times for up to 31 days. No references for changing reminders are issued.",
    "Leer asuntos, horarios y horas de aviso de eventos de hasta 31 días. No se emiten referencias para modificar avisos.",
    "最大 31 日間の予定の件名、時刻、通知日時を読みます。通知を変更するための参照は発行しません。",
  ], ["eventSubject"]);
  outlook("Calendars.ReadBasic", ["calendar.mailbox.view"], [
    "Read subjects, times, cancellations and recurring occurrences and exceptions for up to 31 days in your default calendar.",
    "Leer asuntos, horarios, cancelaciones, repeticiones y excepciones de hasta 31 días en tu calendario predeterminado.",
    "既定の予定表で最大 31 日間の件名、時刻、キャンセル、定期予定の各回と例外を読みます。",
  ], ["subject"]);
}
