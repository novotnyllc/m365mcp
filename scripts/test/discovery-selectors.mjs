// Independent task descriptions. Vary the object and the requested fields
// separately to exercise sibling operations with the same underlying source.
export const selectors = new Map(Object.entries({
  "mail.shared.preview": ["Show a snippet of this delegated Inbox message", "Vista previa del mensaje delegado", "代理アクセス先の受信トレイのメールのプレビュー"],
  "mail.attachments.folderDetail": ["Details of this listed attachment in a mail folder", "Detalles del adjunto seleccionado de una carpeta de correo", "メールフォルダー内で選択した添付の詳細"],
  "sharepoint.items.titles": ["Item titles from this SharePoint list", "Títulos de elementos en la lista de SharePoint", "SharePointリストの項目のタイトル一覧"],
  "sharepoint.versions.title": ["Title of this older SharePoint item version", "Título de una versión previa del elemento de SharePoint", "SharePoint項目の前のバージョンのタイトル"],
  "teams.accessMembers": ["Select an indirect member of the Teams channel", "Elegir un miembro indirecto del canal de Teams", "Teamsチャネルの間接メンバーを選択"],
  "teams.accessMember": ["Roles of the indirect channel member in Teams", "Roles del miembro indirecto del canal de Teams", "Teamsチャネルの間接メンバーの役割"],
  "tasks.planner.bucketOrder": ["Bucket order for this Planner task", "Orden por depósito en Planner", "Plannerのバケット別の並び順"],
  "tasks.planner.progressOrder": ["Progress view ordering in Planner", "Orden de la vista de progreso en Planner", "Plannerの進捗表示の並び順"],
  "tasks.planner.assignmentOrder": ["Assignment view order of a Planner task", "Orden por asignación de la tarea de Planner", "Plannerの担当者表示の並び順"],
  "people.profile.summary": ["My profile display names and skills", "Nombres y habilidades de mi perfil", "自分のプロフィールの表示名とスキル"],
  "people.colleague.summary": ["Display names and skills of this colleague", "Nombres y habilidades de este colega", "同僚の表示名とスキル"],
  "people.contacts.childCompanies": ["Companies of contacts in a subfolder", "Empresas de los contactos de esta subcarpeta", "連絡先のサブフォルダーの会社名"],
  "people.contacts.childCategories": ["Categories of this contact in a subfolder", "Categorías del contacto de esta subcarpeta", "サブフォルダーの連絡先の分類項目"],
  "calendar.availability.suggestions": ["Suggest half-hour meeting slots", "Busca horarios de reunión de media hora", "30分会議の候補日時"],
  "calendar.mailbox.reminders": ["My mailbox reminder times", "Horas de los recordatorios de mi buzón", "メールボックスの通知時刻一覧"],
  "calendar.mailbox.view": ["Events by date for the default calendar in my mailbox", "Eventos por fecha del calendario predeterminado de mi buzón", "メールボックスの既定の予定表の期間内の予定一覧"],
}));
for (const [id, en, es, ja] of [
  ["availability.selfSuggestions", "Suggest a 30-minute meeting slot", "Buscar horarios de reunión de 30 minutos", "30分会議の候補日時"],
  ["availability.selfSchedule", "Free and busy times", "Mi disponibilidad", "空き時間"],
  ["self.reminders", "My reminder times", "Horas de mis recordatorios", "通知時刻"],
  ["self.permissions", "Recipients with access to my default calendar", "Destinatarios con acceso a mi calendario predeterminado", "既定の予定表の共有先一覧"],
  ["self.permission", "Sharing role on my default calendar", "Un permiso en mi calendario predeterminado", "既定の予定表の共有権限"],
  ["self.eventPermissions", "List permissions for the calendar of this event", "Ver el acceso al calendario del evento", "この予定の予定表の共有先一覧"],
  ["self.eventPermission", "One permission on the calendar of this event", "Un permiso en el calendario del evento", "この予定の予定表の共有権限"],
]) selectors.set("calendar." + id, [en + " using my signed-in ID", es + " con el identificador de mi sesión", "サインイン中のIDで" + ja]);
for (const [id, en, es, ja] of [["site", "site", "sitio", "サイト"], ["list", "list", "lista", "リスト"]]) {
  selectors.set("sharepoint." + id + "s.operations", ["Operations to track for the SharePoint " + en, "Operaciones para seguir en SharePoint (" + es + ")", "SharePoint" + ja + "で追跡対象の操作一覧"]);
  selectors.set("sharepoint." + id + "s.operation", ["Track this SharePoint " + en + " operation", "Seguir una operación de SharePoint (" + es + ")", "SharePoint" + ja + "の操作の進捗"]);
  selectors.set("sharepoint.columns." + id + "Format", ["Date format of the SharePoint " + en + " column", "Formato de fecha de columna de SharePoint (" + es + ")", "SharePoint" + ja + "列の日付書式"]);
}
for (const [id, en, es, ja] of [["vertical", "sidebar", "sección vertical", "縦セクション"], ["column", "column", "columna", "列"]]) {
  selectors.set("sharepoint.pages." + id + "PartsAt", ["Identify SharePoint web parts in this " + en, "Tipos de elementos web de SharePoint en la " + es, "SharePointの" + ja + "のWebパーツの種類"]);
  selectors.set("sharepoint.pages." + id + "PartAtIndex", ["SharePoint " + en + " web part at this index", "Elemento web de SharePoint por índice en la " + es, "SharePointの" + ja + "の指定位置のWebパーツ"]);
  selectors.set("sharepoint.pages." + id + "PositionAtIndex", ["Recheck the position of this SharePoint " + en + " web part", "Confirmar posición del elemento web de SharePoint en la " + es, "SharePointの" + ja + "のWebパーツの位置を再確認"]);
}
for (const [id, en, es, ja] of [["shared", "group", "grupo", "グループ"], ["sharepoint", "site", "sitio", "サイト"]]) {
  for (const [kind, a, b, c] of [
    ["children", "List folder contents", "Contenido de la carpeta", "フォルダー内の一覧"],
    ["get", "File metadata", "Metadatos del archivo", "ファイルの詳細"],
    ["versions", "File versions", "Versiones del archivo", "ファイルのバージョン一覧"],
    ["version", "One file version", "Una versión del archivo", "ファイルのバージョンの詳細"],
    ["delta", "Track changes", "Cambios", "差分"],
  ]) selectors.set("files." + id + ".default." + kind, [a + " in the default library of this " + en, b + " en la biblioteca predeterminada del " + es, ja + "の既定ライブラリの" + c]);
}
for (const [id, en, es, ja] of [["groups", "Microsoft 365 group", "grupo de Microsoft 365", "Microsoft 365グループ"], ["sites", "SharePoint site", "sitio de SharePoint", "SharePointサイト"]]) {
  selectors.set("onenote." + id + ".text", ["Plain text of the OneNote page in this " + en, "Texto de la página de OneNote del " + es, ja + "のOneNoteページの本文"]);
  selectors.set("onenote." + id + ".resource", ["A JPEG on the OneNote page in this " + en, "Adjunto de texto de la página de OneNote del " + es, ja + "のOneNoteページの添付JPEG"]);
}
for (const [id, en, es, ja, a, b, c] of [
  ["skills", "a skill", "una aptitud", "スキル", "mentoring tags", "etiquetas de mentoría", "指導タグ"],
  ["projects", "a project", "un proyecto", "プロジェクト", "collaboration tags", "etiquetas de colaboración", "協力タグ"],
  ["interests", "an interest", "un interés", "関心分野", "mentoring tags", "etiquetas de mentoría", "指導タグ"],
  ["languages", "a language", "un idioma", "言語", "proficiency", "dominio", "習熟度"],
  ["positions", "a job role", "un puesto", "職歴", "dates", "fechas", "在職期間"],
  ["education", "a school", "un centro educativo", "学校", "graduation date", "fecha de graduación", "卒業年月"],
  ["certifications", "a certification", "una certificación", "認定資格", "expiration", "vigencia", "有効期間"],
  ["awards", "an award", "un premio", "受賞歴", "issuer", "emisor", "授与団体"],
  ["patents", "a patent", "una patente", "特許", "status", "estado", "状態"],
  ["publications", "a publication", "una publicación", "出版物", "publisher", "editorial", "出版元"],
  ["names", "a display name", "un nombre visible", "表示名", "language", "idioma", "言語"],
  ["account", "a preferred language", "un idioma preferido", "優先言語"],
  ["emails", "a work email type", "un tipo de correo laboral", "勤務先メールの種類"],
  ["phones", "a business phone type", "un tipo de teléfono laboral", "勤務先電話の種類"],
  ["addresses", "a work region", "una región laboral", "勤務地域"],
  ["webAccounts", "a web service", "un servicio web", "ウェブサービス"],
  ["websites", "a website", "un sitio del perfil", "ウェブサイト"],
]) {
  selectors.set("people.colleague." + id + ".select", ["Pick " + en + " for this colleague", "Elegir " + es + " del colega", "同僚の" + ja + "を選択"]);
  selectors.set("people.colleague." + id + ".detail", [(a ?? "Last update") + " for " + en + " of this colleague", (b ?? "Última actualización") + " de " + es + " del colega", "同僚の" + ja + "の" + (c ?? "更新日時")]);
}
