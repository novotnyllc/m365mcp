import { scopedRead } from "./scoped-choices.ts";
import type { Right } from "@m365mcp/broker/src/oauth.ts";
import { isReadContract, type ReadContract } from "@m365mcp/graph/src/contracts.ts";
import { contentProjection } from "./content-policy.ts";
import { localizedGroup, workload } from "./discovery.ts";

type Text = ReadContract["operation"]["label"];
type Topic = { section?: string; title: Text; photo?: true; separate?: true; impact: Pick<Text, "es" | "ja"> & { en?: string } };
export type ReadChoice = Right & { readChoice: Topic & { topic: string; label: Text; content: boolean } };

const workbookAccess = {
  es: "Microsoft exige Files.ReadWrite, que permite modificar archivos. El libro de tu OneDrive del trabajo o centro educativo se abre en una sesión temporal que se cierra o caduca sin guardar los cambios.",
  ja: "Microsoft はファイルを変更できる Files.ReadWrite を要求します。職場または学校の OneDrive のブックを一時セッションで開き、保存せずに閉じるか、セッションの期限切れを待ちます。",
};

const gridAccess = {
  es: "Leer valores, texto visible, formatos numéricos y fórmulas como texto almacenado. Hasta 100 filas, 100 columnas y 2500 celdas en total. Si el contenido no cabe en un resultado, no se devuelve nada. " + workbookAccess.es,
  ja: "セルの値、表示テキスト、数値の書式と、保存されている数式のテキストを取得します。最大 100 行、100 列、合計 2,500 セルまでです。1 回で返せない場合は何も返しません。" + workbookAccess.ja,
};

function listedWorkbook(en: string, es: string, ja: string): Text {
  return {
    en: en + " Choose a workbook from your own work OneDrive file list. The session ends without saving. Microsoft requires Files.ReadWrite, which can also modify files.",
    es: es + " Selecciona un libro de tu lista de archivos. " + workbookAccess.es,
    ja: ja + "自分のファイル一覧からブックを選択します。" + workbookAccess.ja,
  };
}

const listedSheet = listedWorkbook(
  "See sheet names, positions and visibility.",
  "Ver los nombres, las posiciones y la visibilidad de las hojas.",
  "シート名、位置、表示状態を確認します。",
);
const listedTable = listedWorkbook(
  "See table names, styles and whether headers and totals are shown.",
  "Ver nombres y estilos de las tablas y si se muestran los encabezados y los totales.",
  "テーブル名、スタイル、見出しと集計行の表示状態を確認します。",
);

// Titles and impact are reviewed by topic. Every action retains its own grant and localized label.
const topics = new Map<string, Topic>([
  ["calendar.places", {
    separate: true,
    title: { en: "Find rooms and workspaces", es: "Buscar salas y espacios de trabajo", ja: "会議室とワークスペースを探す" },
    impact: {
      es: "Ver nombres, direcciones de correo, capacidad y accesibilidad en silla de ruedas de los lugares de tu organización.",
      ja: "組織内の施設の名前、メールアドレス、定員と車いすでの利用の可否を確認します。",
    },
  }],
  ["calendar.personal", {
    title: { en: "Browse calendars and events", es: "Ver calendarios y eventos", ja: "予定表とイベントを確認" },
    impact: { es: "Según la acción, se pueden ver nombres de calendarios o asuntos, horarios y repeticiones de eventos.", ja: "操作に応じて予定表の名前や予定の件名、日時、繰り返し設定を確認します。" },
  }],
  ["calendar.groups", {
    title: { en: "Find calendar groups", es: "Buscar grupos de calendarios", ja: "予定表グループを探す" },
    impact: { es: "Ver nombres de grupos de calendarios del buzón.", ja: "メールボックス内の予定表グループ名を確認します。" },
  }],
  ["calendar.shared", {
    separate: true,
    title: { en: "Check shared calendar access", es: "Consultar permisos de calendarios compartidos", ja: "共有予定表のアクセス権を確認" },
    impact: {
      es: "Ver qué permite Outlook en cada calendario compartido, incluida la visibilidad de eventos, el acceso a elementos privados y la edición. No se leen ni modifican eventos.",
      ja: "Outlook の各共有予定表で、予定の公開範囲と、非公開の予定の閲覧や編集が許可されるかを確認します。予定の取得や変更は行いません。",
    },
  }],
  ["calendar.availability", {
    title: { en: "Check availability", es: "Consultar disponibilidad", ja: "空き時間を確認" },
    impact: { es: "Consultar la disponibilidad de hasta cinco direcciones durante 31 días como máximo, sin detalles de los eventos.", ja: "最大 5 件のアドレスについて最長 31 日間の空き時間を確認します。予定の詳細は取得しません。" },
  }],
  ["calendar.work", {
    title: { en: "Check work schedules", es: "Consultar horarios de trabajo", ja: "勤務予定を確認" },
    impact: { es: "Ver tu horario habitual y el tipo de lugar de trabajo sin identificar un edificio ni un puesto.", ja: "通常の勤務時間と勤務場所の種類を確認します。建物や座席は特定しません。" },
  }],
  ["people.directory", {
    separate: true,
    title: { en: "Find colleagues", es: "Buscar colegas", ja: "同僚を検索" },
    impact: { es: "Buscar nombres por una dirección de correo de trabajo exacta. Microsoft exige acceso a los datos básicos de los perfiles de toda la organización.", ja: "職場のメールアドレスと完全に一致する名前を検索します。Microsoft は組織全体のプロフィールの基本情報を読み取る権限を要求します。" },
  }],
  ["people.contacts", {
    title: { en: "Find Outlook contacts", es: "Buscar contactos de Outlook", ja: "Outlook の連絡先を探す" },
    impact: { es: "Los datos de un contacto pueden incluir su cargo, correo electrónico y teléfonos de trabajo y móvil.", ja: "連絡先の詳細には役職、メールアドレス、勤務先と携帯の電話番号が含まれることがあります。" },
  }],
  ["people.lists", {
    title: { en: "Find distribution lists", es: "Buscar listas de distribución", ja: "配布リストを探す" },
    impact: { es: "Ver información de tus listas personales de distribución en Outlook.", ja: "Outlook の個人用配布リストの情報を表示します。" },
  }],
  ["people.suggestions", {
    title: { en: "Find suggested contacts", es: "Ver contactos sugeridos", ja: "連絡先の候補を確認" },
    impact: { es: "Ver nombres, empresas, cargos y direcciones de correo de personas y grupos sugeridos según tus interacciones.", ja: "やり取りから提案された人やグループの名前、会社、役職、メールアドレスを表示します。" },
  }],
  ["people.reporting", {
    separate: true,
    title: { en: "Check reporting relationships", es: "Consultar relaciones jerárquicas", ja: "上司と部下を確認" },
    impact: { es: "Ver nombres y direcciones de correo. Microsoft exige acceso a los perfiles de toda la organización.", ja: "名前とメールアドレスを表示します。Microsoft は組織全体のプロフィールを読み取る権限を要求します。" },
  }],
  ["people.profile", {
    title: { en: "Check my work profile", es: "Consultar mi perfil de trabajo", ja: "職場プロフィールを確認" },
    impact: { es: "Ver los datos seleccionados de tu perfil de trabajo.", ja: "職場プロフィールの選択した項目を表示します。" },
  }],
  ["sharepoint.taxonomy", {
    separate: true,
    title: { en: "Check site terminology", es: "Consultar terminología del sitio", ja: "サイトの用語を確認" },
    impact: { es: "Consultar idiomas, grupos o conjuntos de términos del sitio elegido. Microsoft exige TermStore.Read.All para leer los almacenes de términos de la organización.", ja: "選択したサイトの用語ストアの言語、グループ、用語セットを確認します。Microsoft は組織内の用語ストアを読み取れる TermStore.Read.All を要求します。" },
  }],
  ["sharepoint.sites", {
    title: { en: "Find sites", es: "Buscar sitios", ja: "サイトを探す" },
    impact: { es: "Ver información de los sitios de tu organización a los que tienes acceso.", ja: "アクセスできる組織内のサイトの情報を表示します。" },
  }],
  ["sharepoint.lists", {
    title: { en: "Find lists and libraries", es: "Buscar listas y bibliotecas", ja: "リストとライブラリを探す" },
    impact: { es: "Ver nombres y propiedades de listas o bibliotecas de un sitio.", ja: "サイトのリストやライブラリの名前とプロパティを表示します。" },
  }],
  ["sharepoint.items", {
    title: { en: "Check list items", es: "Consultar elementos de listas", ja: "リスト項目を確認" },
    impact: { es: "Ver fechas y tipos de contenido sin leer valores de campos personalizados.", ja: "日付とコンテンツタイプを表示します。カスタムフィールドの値は取得しません。" },
  }],
  ["sharepoint.versions", {
    title: { en: "Check version history", es: "Consultar el historial de versiones", ja: "バージョン履歴を確認" },
    impact: { es: "Ver datos de versiones sin recuperar el contenido anterior.", ja: "過去の内容は取得せず、バージョン情報を表示します。" },
  }],
  ["sharepoint.pages", {
    title: { en: "Find pages and templates", es: "Buscar páginas y plantillas", ja: "ページとテンプレートを探す" },
    impact: { es: "Ver datos de páginas o plantillas, como títulos y diseños, sin leer el contenido.", ja: "本文は取得せず、ページやテンプレートのタイトルやレイアウトなどを確認します。" },
  }],
  ["sharepoint.columns", {
    title: { en: "Check column settings", es: "Ver propiedades de columnas", ja: "列の設定を確認" },
    impact: { es: "Ver nombres y propiedades de las columnas seleccionadas.", ja: "選択した列の名前とプロパティを確認します。" },
  }],
  ["sharepoint.types", {
    title: { en: "Check content types", es: "Consultar tipos de contenido", ja: "コンテンツタイプを確認" },
    impact: { es: "Ver información de los tipos de contenido seleccionados.", ja: "選択したコンテンツタイプの情報を表示します。" },
  }],
  ["excel.functions", {
    separate: true,
    title: { en: "Calculate with Excel functions", es: "Calcular con funciones de Excel", ja: "Excel 関数で計算" },
    impact: { en: "Microsoft requires Files.ReadWrite, which can modify files. A workbook in your work or school OneDrive hosts the calculation in a temporary session without saving changes. The calculation uses your numbers and any required true or false flags. It does not request cells, ranges or formulas.", es: "Microsoft exige Files.ReadWrite, que permite modificar archivos. Un libro de tu OneDrive del trabajo o centro educativo solo aloja el cálculo en una sesión temporal que se cierra o caduca sin guardar cambios. El cálculo usa los números que indiques y, cuando corresponda, valores de verdadero o falso. No solicita celdas, rangos ni fórmulas.", ja: "Microsoft はファイルを変更できる Files.ReadWrite を要求します。職場または学校の OneDrive のブックは一時セッションで計算を実行するだけで、保存せずに閉じるか期限切れを待ちます。指定した数値と、必要に応じて真偽値を使って計算します。セル、範囲、数式は指定しません。" },
  }],
  ["excel.functions.dates", {
    separate: true,
    title: { en: "Calculate with Excel dates", es: "Calcular con fechas en Excel", ja: "Excel で日付を計算" },
    impact: {
      en: "Send numbers and any required true or false flags to Excel. The same serial number can represent different dates in workbooks using the 1900 or 1904 date system. The session uses your work OneDrive workbook without saving changes. Microsoft requires Files.ReadWrite, which can modify files.",
      es: "Enviar números y, cuando corresponda, valores de verdadero o falso a Excel. El mismo número de serie puede representar fechas distintas según el sistema de fechas del libro (1900 o 1904). " + workbookAccess.es,
      ja: "数値と、必要に応じて真偽値を Excel に送信します。同じシリアル値でもブックの日付システム（1900 年または 1904 年）により日付が異なることがあります。" + workbookAccess.ja,
    },
  }],
  ["excel.functions.text", {
    separate: true,
    title: { en: "Calculate with text in Excel", es: "Calcular con texto en Excel", ja: "Excel で文字列を計算" },
    impact: {
      en: "Send the supplied text or numbers to Microsoft Excel for calculation. Each text input can contain up to 256 characters. The session uses your work OneDrive workbook without reading cells or saving changes. Microsoft requires Files.ReadWrite, which can modify files.",
      es: "Enviar el texto o los números proporcionados a Microsoft Excel para el cálculo, sin leer celdas. Cada texto de entrada puede tener hasta 256 caracteres. " + workbookAccess.es,
      ja: "指定した文字列や数値を Microsoft Excel に送信して計算します。文字列は 1 項目あたり最大 256 文字で、セルは読み取りません。" + workbookAccess.ja,
    },
  }],
  ["excel.workbook", {
    separate: true,
    title: { en: "Inspect workbook structure", es: "Consultar la estructura de un libro", ja: "ブックの構成を確認" },
    impact: workbookAccess,
  }],
  ["excel.ranges", {
    separate: true,
    title: { en: "Inspect cell ranges", es: "Consultar rangos de celdas", ja: "セル範囲を確認" },
    impact: {
      es: "Ver las propiedades de formato seleccionadas de un rango sin leer los valores de las celdas. " + workbookAccess.es,
      ja: "指定した範囲の選択した書式を確認します。セルの値は取得しません。" + workbookAccess.ja,
    },
  }],
  ["excel.tables", {
    separate: true,
    title: { en: "Read table contents", es: "Leer contenido de tablas", ja: "テーブルの内容を読む" },
    impact: gridAccess,
  }],
  ["files.drives", {
    title: { en: "Find my drives", es: "Buscar mis unidades", ja: "自分のドライブを探す" },
    impact: { es: "Ver nombres y tipos de unidades personales y de trabajo.", ja: "個人用と仕事用のドライブの名前と種類を表示します。" },
  }],
  ["files.drive", {
    title: { en: "Browse files and versions", es: "Explorar archivos y versiones", ja: "ファイルとバージョンを確認" },
    impact: { es: "Ver detalles de archivos, carpetas o versiones sin descargar el contenido.", ja: "ファイル、フォルダー、バージョンの情報を表示します。内容はダウンロードしません。" },
  }],
  ["files.document", {
    separate: true,
    title: { en: "Read saved documents", es: "Leer documentos guardados", ja: "保存済みドキュメントを読む" },
    impact: {
      en: "Extract some text or values from a file you own. Formatting can hide content that still appears in the extract.",
      es: "Extraer parte del texto o los valores de un archivo propio. El formato puede ocultar contenido que se incluye en la extracción.",
      ja: "自分のファイルから一部のテキストや値を抽出します。書式によって非表示になっている内容も含まれる場合があります。",
    },
  }],
  ["mail.shared", {
    separate: true,
    title: { en: "Check a delegated Inbox", es: "Consultar una bandeja de entrada delegada", ja: "代理アクセス先の受信トレイを確認" },
    impact: {
      es: "Consultar el nombre, el total de elementos y el número de no leídos en la bandeja de entrada de otro miembro que ya te ha dado acceso.",
      ja: "代理アクセスを許可された別のメンバーの受信トレイの名前、総件数と未読件数を確認します。",
    },
  }],
  ["mail.notes", {
    title: { en: "Find Outlook notes", es: "Buscar notas de Outlook", ja: "Outlook のメモを探す" },
    impact: { es: "Consultar información de notas o adjuntos sin descargar archivos.", ja: "メモや添付情報を表示します。添付ファイルはダウンロードしません。" },
  }],
  ["mail.categories", {
    title: { en: "Check categories", es: "Consultar categorías", ja: "分類項目を確認" },
    impact: { es: "Consultar nombres y colores de categorías de Outlook.", ja: "Outlook の分類項目の名前と色を表示します。" },
  }],
  ["mail.rules", {
    title: { en: "Check Inbox rules", es: "Consultar reglas de correo", ja: "受信トレイのルールを確認" },
    impact: { es: "Consultar los nombres, el orden y el estado de las reglas.", ja: "ルールの名前、順序、有効かどうかを確認します。" },
  }],
  ["mail.attachments", {
    title: { en: "Find attachments", es: "Buscar adjuntos", ja: "添付ファイルを探す" },
    impact: { es: "Ver nombres, tipos y tamaños de adjuntos sin descargar archivos.", ja: "添付ファイルの名前、種類、サイズを表示します。内容はダウンロードしません。" },
  }],
  ["mail.folders", {
    title: { en: "Browse mail folders", es: "Explorar carpetas de correo", ja: "メールフォルダーを確認" },
    impact: { es: "Consultar información de las carpetas de tu buzón y sus elementos.", ja: "メールボックスのフォルダーと項目の情報を確認します。" },
  }],
  ["mail.messages", {
    title: { en: "Check message status", es: "Ver el estado de los mensajes", ja: "メールの状態を確認" },
    impact: { es: "Ver el estado de los mensajes. Las listas pueden incluir el asunto, las categorías y las marcas.", ja: "メールの状態を確認します。一覧には件名、分類項目、フラグが含まれる場合があります。" },
  }],
  ["mail.focused", {
    title: { en: "Check Focused Inbox", es: "Ver la bandeja Prioritarios", ja: "優先受信トレイを確認" },
    impact: { es: "Ver las direcciones de los remitentes y cómo los clasifica la bandeja Prioritarios.", ja: "送信者のアドレスと優先受信トレイの分類を確認します。" },
  }],
  ["mail.settings", {
    title: { en: "Check mailbox settings", es: "Consultar la configuración del buzón", ja: "メール設定を確認" },
    impact: { es: "Consultar esta opción de Outlook sin modificarla.", ja: "Outlook の設定を変更せずに確認します。" },
  }],
  ["meetings.events", {
    separate: true,
    title: {
      en: "Webinars and town halls you organize or co-organize",
      es: "Seminarios web y asambleas que organizas o coorganizas",
      ja: "自分が主催または共同主催するウェビナーとタウンホール",
    },
    impact: {
      es: "Ver título, estado, audiencia y horario de eventos que organizas o coorganizas. Microsoft requiere aprobación del administrador.",
      ja: "主催または共同主催するイベントのタイトル、状態、対象者、日時を確認します。Microsoft の管理者の同意が必要です。",
    },
  }],
  ["meetings.online", {
    title: { en: "Look up meetings", es: "Buscar reuniones", ja: "会議を探す" },
    impact: { es: "Ver los detalles de una reunión en línea a la que tienes acceso.", ja: "参加または主催するオンライン会議の情報を確認します。" },
  }],
  ["meetings.attendance", {
    title: { en: "Check attendance", es: "Consultar la asistencia", ja: "出席状況を確認" },
    impact: { es: "Los registros individuales incluyen nombres, roles y horas de entrada y salida.", ja: "個別の出席記録には名前、役割、参加時刻、退出時刻が含まれます。" },
  }],
  ["meetings.recordings", {
    title: { en: "Find recordings", es: "Buscar grabaciones", ja: "録画を探す" },
    impact: { es: "Ver información de las grabaciones sin reproducirlas.", ja: "録画の情報を確認します。映像は取得しません。" },
  }],
  ["meetings.transcripts", {
    title: { en: "Find transcripts", es: "Buscar transcripciones", ja: "文字起こしを探す" },
    impact: { es: "Ver información de las transcripciones sin leer el texto.", ja: "文字起こしの情報を確認します。本文は取得しません。" },
  }],
  ["onenote.sharedNotebooks", {
    separate: true,
    title: { en: "Find shared notebooks", es: "Buscar blocs compartidos", ja: "共有ノートブックを探す" },
    impact: { es: "Ver nombres, fechas y estado de blocs de notas compartidos contigo como lector o colaborador.", ja: "閲覧者または共同作成者として共有されたノートブックの名前、日付、状態を確認します。" },
  }],
  ["onenote.sharedGroups", {
    separate: true,
    title: { en: "Browse shared section groups", es: "Ver grupos de secciones compartidos", ja: "共有セクショングループを確認" },
    impact: { es: "Ver nombres y fechas de grupos de secciones de un bloc compartido contigo.", ja: "共有されたノートブックのセクショングループ名や日付を確認します。" },
  }],
  ["onenote.sharedSections", {
    separate: true,
    title: { en: "Browse shared sections", es: "Ver secciones compartidas", ja: "共有セクションを確認" },
    impact: { es: "Ver nombres, fechas y estado de secciones de un bloc compartido contigo.", ja: "共有されたノートブックのセクション名、日付、状態を確認します。" },
  }],
  ["onenote.sharedPages", {
    separate: true,
    title: { en: "Browse shared pages", es: "Ver páginas compartidas", ja: "共有ページを確認" },
    impact: { es: "Ver títulos y fechas de las páginas compartidas sin leer su contenido.", ja: "共有ページのタイトルと日付を確認します。本文は取得しません。" },
  }],
  ["onenote.notebooks", {
    title: { en: "Find notebooks", es: "Buscar blocs de notas", ja: "ノートブックを探す" },
    impact: { es: "Consultar información sobre tus propios blocs de notas.", ja: "所有するノートブックの情報を確認します。" },
  }],
  ["onenote.groups", {
    title: { en: "Browse section groups", es: "Explorar grupos de secciones", ja: "セクショングループを確認" },
    impact: { es: "Ver cómo se agrupan las secciones de tus blocs.", ja: "自分のノートブックのセクショングループを確認します。" },
  }],
  ["onenote.sections", {
    title: { en: "Browse sections", es: "Explorar secciones", ja: "セクションを確認" },
    impact: { es: "Consultar información de las secciones de tus blocs.", ja: "自分のノートブックのセクション情報を表示します。" },
  }],
  ["onenote.pages", {
    title: { en: "Find pages", es: "Buscar páginas", ja: "ページを探す" },
    impact: { es: "Ver datos de las páginas sin leer el contenido.", ja: "ページの本文を取得せずに情報を表示します。" },
  }],
  ["tasks.todo", {
    title: { en: "To Do lists and tasks", es: "Listas y tareas de To Do", ja: "To Do のリストとタスク" },
    impact: { es: "Consultar los datos seleccionados de To Do, incluidas las listas compartidas.", ja: "選択した To Do の情報を表示します。共有リストも含まれます。" },
  }],
  ["tasks.planner", {
    title: { en: "Planner plans and tasks", es: "Planes y tareas de Planner", ja: "Planner のプランとタスク" },
    impact: { es: "Consultar los datos seleccionados de Planner, incluidos los planes compartidos.", ja: "選択した Planner の情報を表示します。共有プランも含まれます。" },
  }],
  ["teams.tabs", {
    separate: true,
    title: { en: "Find Teams tabs", es: "Buscar pestañas de Teams", ja: "Teams のタブを確認" },
    impact: {
      en: "Microsoft requires permission to read tab names and settings across Teams. This choice returns only names and protected references in the selected chat or channel.",
      es: "Microsoft exige permiso para leer nombres y configuraciones de pestañas en todo Teams. Esta opción solo devuelve nombres y referencias protegidas del chat o canal seleccionado.",
      ja: "Microsoft は Teams 全体のタブ名と設定を読み取る権限を要求します。ここでは選択したチャットまたはチャネルのタブ名と保護された参照だけを返します。",
    },
  }],
  ["teams.participantPresence", {
    separate: true,
    title: { en: "Check a participant’s availability", es: "Consultar la disponibilidad de un participante", ja: "チャット参加者のプレゼンスを確認" },
    impact: {
      es: "Consultar la disponibilidad y la actividad de un participante de tu organización verificado en uno de tus chats. Microsoft exige permiso para leer la presencia de toda la organización.",
      ja: "自分のチャットで確認済みの組織内の参加者 1 人のプレゼンスとアクティビティを取得します。Microsoft は組織全体のプレゼンスを読み取る権限を要求します。",
    },
  }],
  ["teams.messageContent", {
    separate: true,
    title: { en: "Read Teams messages", es: "Leer mensajes de Teams", ja: "Teams のメッセージを読む" },
    impact: {
      es: "Leer el texto, las menciones, las fechas y los nombres y tipos de adjuntos de un mensaje seleccionado. Se excluyen enlaces y archivos.",
      ja: "選択したメッセージ 1 件の本文、メンション、日時、添付ファイルの名前と種類を読み取ります。リンクとファイル自体は含みません。",
    },
  }],
  ["teams.membership", {
    title: { en: "Find teams and members", es: "Buscar equipos y miembros", ja: "チームとメンバーを探す" },
    impact: { es: "Ver los nombres de los equipos y, según la acción, nombres y roles de miembros con acceso directo o a través de un canal compartido.", ja: "チーム名を確認します。操作によっては、直接または共有チャネル経由でアクセスするメンバーの名前と役割も表示します。" },
  }],
  ["teams.presence", {
    title: { en: "Check availability", es: "Consultar disponibilidad", ja: "プレゼンスを確認" },
    impact: { es: "Ver tu disponibilidad y actividad actuales.", ja: "自分の現在の状態とアクティビティを確認します。" },
  }],
  ["teams.channels", {
    title: { en: "Browse channels and posts", es: "Explorar canales y publicaciones", ja: "チャネルと投稿を確認" },
    impact: { es: "Consultar los datos seleccionados sin leer el texto de las publicaciones.", ja: "選択した情報を表示します。投稿の本文は取得しません。" },
  }],
  ["teams.chats", {
    title: { en: "Find chats and participants", es: "Buscar chats y participantes", ja: "チャットと参加者を探す" },
    impact: { es: "Consultar los datos seleccionados sin leer el texto de los mensajes.", ja: "選択した情報を表示します。メッセージ本文は取得しません。" },
  }],
]);

const columnSettings: Topic = {
  separate: true,
  title: { en: "Inspect column choices", es: "Consultar opciones de columnas", ja: "列の選択肢を確認" },
  impact: {
    es: "Ver las opciones de una columna, los límites de texto y la configuración de índices y valores únicos. No se leen los valores de los elementos.",
    ja: "列の選択肢、テキストの制限、インデックスと値の一意性の設定を確認します。項目の値は取得しません。",
  },
};
const typeColumnSettings: Topic = {
  ...columnSettings,
  impact: {
    es: "Ver las opciones, los límites de texto y los ajustes de etiquetas de una columna de tipo de contenido, sin abrir el conjunto de términos.",
    ja: "コンテンツタイプの列の選択肢、テキストの制限、タグの設定を確認します。用語セットは開きません。",
  },
};
const pageParts: Topic = {
  separate: true,
  title: { en: "Inspect web parts", es: "Consultar elementos web", ja: "Web パーツを確認" },
  impact: {
    es: "Ver los títulos y las versiones de datos disponibles de los elementos web sin leer el cuerpo de la página ni su configuración.",
    ja: "Web パーツのタイトルとデータのバージョンがあれば取得します。ページの本文や設定は取得しません。",
  },
};

// Content and broader searches are separate decisions even where the provider scope and topic also cover metadata.
const individual = new Map<string, Topic>([
  ["teams.chat", {
    separate: true,
    title: { en: "Read a chat topic", es: "Leer el tema de un chat", ja: "チャットのトピックを読む" },
    impact: {
      es: "Ver el tema, el tipo de chat y si está oculto en tu lista. No se incluye el texto de los mensajes.",
      ja: "チャットのトピック、種類と自分の一覧で非表示かどうかを確認します。メッセージ本文は取得しません。",
    },
  }],
  ["sharepoint.columns.listColumn", columnSettings],
  ["sharepoint.columns.siteColumn", columnSettings],
  ["sharepoint.columns.listTypeColumn", typeColumnSettings],
  ["sharepoint.columns.siteTypeColumn", typeColumnSettings],
  ["sharepoint.pages.parts", pageParts],
  ["sharepoint.pages.verticalParts", pageParts],
  ["sharepoint.pages.columnParts", pageParts],
  ["sharepoint.pages.part", pageParts],
  ["sharepoint.pages.position", pageParts],
  ["sharepoint.sites.search", {
    separate: true,
    title: { en: "Search for sites", es: "Buscar sitios", ja: "サイトを検索" },
    impact: {
      es: "Buscar sitios de la organización por palabra clave. Antes de consultar listas o páginas, hay que verificar el sitio seleccionado.",
      ja: "キーワードで組織内のサイトを検索します。リストやページを取得するには先に選択したサイトの確認が必要です。",
    },
  }],
  ["sharepoint.items.title", {
    separate: true,
    title: { en: "Read an item title", es: "Leer título de un elemento", ja: "項目のタイトルを読む" },
    impact: {
      es: "Leer solo el campo de título de un elemento seleccionado de la lista, sin otros campos ni adjuntos.",
      ja: "選択したリスト項目 1 件のタイトルだけを読み取ります。他のフィールドと添付ファイルは含みません。",
    },
  }],
  ["files.drive.root.get", {
    separate: true,
    title: { en: "Verify my work OneDrive", es: "Verificar mi OneDrive de trabajo", ja: "職場用 OneDrive を確認" },
    impact: {
      en: "Verify the top level of your own work OneDrive and return only a protected reference. Listing, creating or replacing files requires separate permission.",
      es: "Verificar la raíz de tu OneDrive de trabajo y devolver solo una referencia protegida. Listar, crear o reemplazar archivos requiere permisos independientes.",
      ja: "自分の職場用 OneDrive のルートを確認し、保護された参照だけを返します。ファイルの一覧表示、作成、置き換えにはそれぞれ別の許可が必要です。",
    },
  }],
  ["files.drive.root.byName.get", {
    separate: true,
    title: { en: "Find a file by name", es: "Buscar un archivo por nombre", ja: "名前でファイルを検索" },
    impact: {
      en: "Check one exact TXT, DOCX, PPTX or XLSX filename in the top level of your work OneDrive. Returns its name, size and a protected reference without listing other files. Files marked as shared are excluded. Reading contents or replacing a file requires separate access. JavaScript cannot use this lookup or its references.",
      es: "Buscar un TXT, DOCX, PPTX o XLSX por nombre exacto en la raíz de tu OneDrive de trabajo. Devuelve su nombre, tamaño y una referencia protegida sin listar otros archivos. Se excluyen los marcados como compartidos. Leer el contenido o reemplazar el archivo requiere otro permiso. JavaScript no puede usar esta búsqueda ni sus referencias.",
      ja: "職場用 OneDrive の最上位で TXT、DOCX、PPTX、XLSX のファイル名を完全一致で検索し、名前、サイズ、保護された参照を返します。他のファイルは一覧表示せず、共有表示のあるファイルは除外します。内容の読み取りや置き換えには別の許可が必要です。JavaScript はこの検索や参照を使用できません。",
    },
  }],
  ["files.drive.root.search", {
    separate: true,
    title: { en: "Search drive files", es: "Buscar archivos de la unidad", ja: "ドライブ内のファイルを検索" },
    impact: {
      es: "Buscar desde la raíz de una unidad a la que tienes acceso. La búsqueda puede tener en cuenta más que el nombre. Solo se devuelven metadatos como el nombre, el tamaño, el tipo de archivo o el número de elementos.",
      ja: "アクセス可能なドライブのルートから検索します。名前以外も検索対象になる場合があります。取得するのは名前、サイズ、ファイルの種類、フォルダー内の項目数などのメタデータだけです。",
    },
  }],
  ["onenote.sharedText", {
    separate: true,
    title: { en: "Read shared page text", es: "Leer texto de una página compartida", ja: "共有ページの本文を読む" },
    impact: {
      es: "Leer el texto de una página de un bloc compartido contigo, sin enlaces, imágenes, adjuntos ni formato complejo.",
      ja: "共有されたノートブックの 1 ページの本文を読み取ります。リンク、画像、添付ファイル、複雑な書式は含みません。",
    },
  }],
  ["onenote.text", {
    separate: true,
    title: { en: "Read page text", es: "Leer texto de página", ja: "ページ本文を読む" },
    impact: { es: "Leer el texto de una página seleccionada sin enlaces, imágenes, adjuntos ni formato complejo.", ja: "選択した 1 ページの本文を読み取ります。リンク、画像、添付ファイル、複雑な書式は含みません。" },
  }],
  ["meetings.transcripts.content", {
    separate: true,
    title: { en: "Read transcript text", es: "Leer transcripciones", ja: "文字起こしを読む" },
    impact: { es: "Leer texto y nombres de oradores de una transcripción de tamaño limitado para una reunión de calendario vigente que organizaste o a la que te invitaron. Depende de la configuración del administrador.", ja: "自分が開催したか招待された有効な予定表の会議について、文字起こし 1 件の本文と発言者名をサイズ制限付きで読み取ります。管理者の設定によっては利用できません。" },
  }],
  ["people.profile.emails", {
    separate: true,
    title: { en: "Read profile email addresses", es: "Ver direcciones de correo del perfil", ja: "プロフィールのメールアドレスを確認" },
    impact: {
      es: "Leer las direcciones de correo y sus tipos en tu perfil de trabajo. Puede incluir direcciones personales.",
      ja: "職場のプロフィールにあるメールアドレスと種類を読み取ります。個人用アドレスが含まれる場合があります。",
    },
  }],
  ["people.profile.phones", {
    separate: true,
    title: { en: "Read profile phone numbers", es: "Ver teléfonos del perfil", ja: "プロフィールの電話番号を確認" },
    impact: {
      es: "Leer números de teléfono y sus tipos en tu perfil de trabajo. Puede incluir números personales.",
      ja: "職場のプロフィールにある電話番号と種類を読み取ります。個人用の電話番号が含まれる場合があります。",
    },
  }],
  ["people.profile.image", {
    separate: true, photo: true,
    title: { en: "Read my photo", es: "Leer mi foto", ja: "自分の写真を取得" },
    impact: { es: "Acceder a tu foto de perfil. Solo JPEG de línea base de hasta 10 000 bytes y 1024 × 1024 píxeles.", ja: "自分のプロフィール写真を取得します。最大 10,000 バイト、1,024 × 1,024 ピクセルのベースライン JPEG のみです。" },
  }],
  ["people.contacts.image", {
    separate: true, photo: true,
    title: { en: "Read a contact photo", es: "Leer foto de contacto", ja: "連絡先の写真を取得" },
    impact: { es: "Acceder a la foto de un contacto de tu carpeta predeterminada. Solo JPEG de línea base de hasta 10 000 bytes y 1024 × 1024 píxeles.", ja: "既定のフォルダーにある連絡先の写真を取得します。最大 10,000 バイト、1,024 × 1,024 ピクセルのベースライン JPEG のみです。" },
  }],
  ["people.contacts.folderImage", {
    separate: true, photo: true,
    title: { en: "Read a contact photo", es: "Leer foto de contacto", ja: "連絡先の写真を取得" },
    impact: { es: "Acceder a la foto de un contacto de una carpeta personalizada. Solo JPEG de línea base de hasta 10 000 bytes y 1024 × 1024 píxeles.", ja: "カスタムフォルダーにある連絡先の写真を取得します。最大 10,000 バイト、1,024 × 1,024 ピクセルのベースライン JPEG のみです。" },
  }],
  ["files.textRange", {
    separate: true,
    title: { en: "Read text ranges", es: "Leer fragmentos de texto", ja: "テキストの範囲を読む" },
    impact: { es: "Leer un intervalo limitado de bytes de tus archivos .txt locales.", ja: "自分のローカル .txt ファイルから指定範囲のバイトを読み取ります。" },
  }],
  ["tasks.planner.details", {
    separate: true,
    title: { en: "Read task details", es: "Leer detalles de tareas", ja: "タスクの詳細を読む" },
    impact: { es: "Leer la descripción, los títulos y el estado de la lista de comprobación y las etiquetas de referencia de una tarea de Planner. No se incluyen enlaces ni identidades.", ja: "Planner タスクの説明、チェックリストの項目名と状態、参照ラベルを読み取ります。リンクや個人の識別情報は含みません。" },
  }],
  ["tasks.planner.comments", {
    separate: true,
    title: { en: "Read task comments", es: "Leer comentarios de tareas", ja: "タスクのコメントを読む" },
    impact: { es: "Leer el texto y las horas de los comentarios de una tarea de Planner. Se oculta el texto eliminado o no compatible.", ja: "Planner タスクのコメント本文と投稿時刻を読み取ります。削除済みのメッセージや未対応の形式の本文は表示しません。" },
  }],
]);

// Keep these choices independent even when a related personal read is in a preset.
function independent(title: Text, choices: Record<string, Topic["impact"]>) {
  for (const [id, impact] of Object.entries(choices)) individual.set(id, { title, separate: true, impact });
}

independent({ en: "Check my chats", es: "Consultar mis chats", ja: "自分のチャットを確認" }, {
  "teams.myChat": {
    es: "Ver cuándo leíste por última vez el chat elegido y si está oculto en tu lista.",
    ja: "一覧で選んだチャットを最後に読んだ日時と非表示かどうかを確認します。",
  },
  "teams.myChatMessages": {
    es: "Ver tipos y fechas de mensajes de un chat de tu lista. Para leer el texto hace falta otro permiso.",
    ja: "自分の一覧にあるチャットのメッセージの種類と日時を取得します。本文の読み取りには別の許可が必要です。",
  },
});

independent({ en: "Check inline items", es: "Comprobar elementos incrustados", ja: "埋め込み項目を確認" }, {
  "teams.chatHostedItem": {
    es: "Comprobar si el elemento aún está en el mensaje del chat. Solo se devuelve una referencia protegida.",
    ja: "チャットのメッセージ内にその項目が残っているかを確認し、保護された参照だけを返します。",
  },
  "teams.postHostedItem": {
    es: "Comprobar si el elemento aún está en la publicación del canal. Solo se devuelve una referencia protegida.",
    ja: "チャネルの投稿内にその項目が残っているかを確認し、保護された参照だけを返します。",
  },
  "teams.replyHostedItem": {
    es: "Comprobar si el elemento aún está en la respuesta del canal. Solo se devuelve una referencia protegida.",
    ja: "チャネルの返信内にその項目が残っているかを確認し、保護された参照だけを返します。",
  },
});

const tagAccess = {
  es: " Microsoft exige permiso para leer las etiquetas de Teams y sus miembros.",
  ja: "Microsoft は Teams のタグとメンバーの読み取り権限を要求します。",
};
independent({ en: "Check team tags", es: "Consultar etiquetas del equipo", ja: "チームのタグを確認" }, {
  "teams.tags": {
    es: "Ver los nombres y el número de miembros de las etiquetas de un equipo al que perteneces." + tagAccess.es,
    ja: "参加中のチームのタグ名と各タグの人数を取得します。" + tagAccess.ja,
  },
  "teams.tag": {
    es: "Ver el nombre y el número de miembros de una etiqueta." + tagAccess.es,
    ja: "選んだタグの名前と人数を取得します。" + tagAccess.ja,
  },
  "teams.tagMembers": {
    es: "Ver los nombres de las personas asignadas a una etiqueta." + tagAccess.es,
    ja: "選んだタグに属するメンバーの名前を一覧表示します。" + tagAccess.ja,
  },
  "teams.tagMember": {
    es: "Consultar el nombre de una persona asignada a una etiqueta." + tagAccess.es,
    ja: "タグに属するメンバー 1 人の名前を確認します。" + tagAccess.ja,
  },
});

const libraryItems = {
  en: "See names, sizes and modification times at the top level of the selected library in your organization. No file contents or sharing links are returned.",
  es: "Ver nombres, tamaños y fechas de modificación en el primer nivel de la biblioteca seleccionada de tu organización. Se omiten el contenido y los enlaces para compartir.",
  ja: "組織内で選んだライブラリの最上位にある項目の名前、サイズ、更新日時を確認します。ファイルの内容や共有リンクは取得しません。",
};

const libraryBrowse = {
  en: "See names, sizes, modification times and folder counts, with protected references for further browsing. No file contents or sharing links are returned.",
  es: "Ver nombres, tamaños, fechas de modificación y cantidades de elementos por carpeta, con referencias protegidas para seguir explorando. No se incluyen contenidos ni enlaces para compartir.",
  ja: "名前、サイズ、更新日時、フォルダー内の項目数と、さらに参照するための保護された参照を取得します。ファイルの内容や共有リンクは取得しません。",
};
const libraryDetail = {
  en: "See one listed item’s name, size, creation and modification times and folder count. No file contents or sharing links are returned.",
  es: "Ver el nombre, tamaño, fechas de creación y modificación y cantidad de elementos de una carpeta o archivo de la lista. No se incluyen contenidos ni enlaces para compartir.",
  ja: "一覧から選んだ項目の名前、サイズ、作成日時、更新日時、フォルダー内の項目数を確認します。ファイルの内容や共有リンクは取得しません。",
};

independent({ en: "Find team files", es: "Buscar archivos de un equipo", ja: "チームのファイルを探す" }, {
  "files.teams.libraries": {
    en: "List library names, types and protected references for a team you directly joined in your organization. No file contents or sharing links are returned.",
    es: "Ver los nombres y tipos de las bibliotecas de un equipo de tu organización al que perteneces directamente. Solo se devuelven referencias protegidas, sin archivos ni enlaces.",
    ja: "組織内で直接参加しているチームのライブラリ名、種類、保護された参照を取得します。ファイルやリンクは含みません。",
  },
  "files.teams.root": libraryItems,
  "files.teams.browse": libraryBrowse,
  "files.teams.children": libraryBrowse,
  "files.teams.get": libraryDetail,
});
independent({ en: "Find group files", es: "Buscar archivos de un grupo", ja: "グループのファイルを探す" }, {
  "files.shared.library": {
    en: "See the name, type and protected reference of the default library of a Microsoft 365 group you belong to directly. No file contents or sharing links are returned.",
    es: "Ver el nombre, el tipo y la referencia protegida de la biblioteca predeterminada de un grupo de Microsoft 365 al que perteneces directamente. No incluye archivos ni enlaces.",
    ja: "直接所属している Microsoft 365 グループの既定ライブラリの名前、種類、保護された参照を取得します。ファイルやリンクは含みません。",
  },
  "files.shared.root": libraryItems,
  "files.shared.browse": libraryBrowse,
  "files.shared.children": libraryBrowse,
  "files.shared.get": libraryDetail,
});
independent({ en: "Find SharePoint files", es: "Buscar archivos de SharePoint", ja: "SharePoint のファイルを探す" }, {
  "files.sharepoint.libraries": {
    en: "List library names, types and protected references on a verified SharePoint site in your organization. No file contents or sharing links are returned.",
    es: "Ver nombres, tipos y referencias protegidas de las bibliotecas de un sitio verificado de SharePoint de tu organización, sin archivos ni enlaces.",
    ja: "組織内の確認済み SharePoint サイトにあるライブラリの名前、種類、保護された参照を取得します。ファイルやリンクは含みません。",
  },
  "files.sharepoint.default": {
    en: "See the name, type and protected reference of the default library on a verified SharePoint site in your organization. No file contents or sharing links are returned.",
    es: "Ver el nombre, el tipo y la referencia protegida de la biblioteca predeterminada de un sitio verificado de SharePoint de tu organización, sin archivos ni enlaces.",
    ja: "組織内の確認済み SharePoint サイトの既定ライブラリの名前、種類、保護された参照を取得します。ファイルやリンクは含みません。",
  },
  "files.sharepoint.root": libraryItems,
  "files.sharepoint.browse": libraryBrowse,
  "files.sharepoint.children": libraryBrowse,
  "files.sharepoint.get": libraryDetail,
});

independent({ en: "Inspect library files", es: "Consultar archivos de biblioteca", ja: "ライブラリのファイルを確認" }, {
  "sharepoint.items.file": {
    es: "Ver el nombre, el tamaño y las fechas de un archivo de biblioteca. Se omiten el contenido y los enlaces.",
    ja: "ライブラリ内のファイル名、サイズ、日時を確認します。内容やリンクは取得しません。",
  },
});
independent({ en: "Check SharePoint activity", es: "Consultar actividad de SharePoint", ja: "SharePoint の利用状況を確認" }, {
  "sharepoint.lists.activity": {
    es: "Ver las fechas y horas de actividad reciente en una lista o biblioteca. No incluye nombres ni contenido.",
    ja: "リストまたはライブラリの最近の操作日時を確認します。名前や項目の内容は取得しません。",
  },
  "sharepoint.items.activity": {
    es: "Ver las fechas y horas de actividad reciente de un elemento, sin identificar a las personas.",
    ja: "リストまたはライブラリの項目 1 件の最近の操作日時を確認します。操作した人は特定しません。",
  },
  "sharepoint.sites.views": {
    es: "Ver el total de visitas, la cantidad de visitantes únicos y posibles lagunas en los datos de un sitio, sin identificar a los visitantes.",
    ja: "サイトの総閲覧数、閲覧者数、データの欠損状況を確認します。閲覧者の個人情報は含みません。",
  },
  "sharepoint.sites.weekViews": {
    es: "Ver las visitas, la cantidad de visitantes únicos y posibles lagunas de los últimos siete días, sin identificar a los visitantes.",
    ja: "過去 7 日間のサイト閲覧数、閲覧者数、データの欠損状況を確認します。閲覧者の個人情報は含みません。",
  },
});

const resourceKinds = {
  en: " Choose one of the first ten images or files on a page in a direct section. Only plain text or small JPEG bytes are returned. Images are not decoded or verified safe.",
  es: " Elige una de las primeras diez imágenes o archivos de una página de una sección directa. Solo se devuelve texto sin formato o un JPEG pequeño. No se decodifica ni se garantiza la seguridad de la imagen.",
  ja: "直下のセクションのページにある先頭 10 件の画像・ファイルから 1 件を選び、プレーンテキストまたは小さな JPEG データを取得します。画像はデコードせず、安全性も保証されません。",
};
independent({ en: "Read OneNote attachments", es: "Leer adjuntos de OneNote", ja: "OneNote の添付ファイルを読む" }, {
  "onenote.resource": {
    en: "Read an item in a notebook you own." + resourceKinds.en,
    es: "Leer un elemento de un bloc de tu propiedad." + resourceKinds.es,
    ja: "自分が所有するノートブックが対象です。" + resourceKinds.ja,
  },
  "onenote.sharedResource": {
    en: "Read an item in a shared notebook where you are a reader or contributor. Microsoft requires access to all notebooks you can read." + resourceKinds.en,
    es: "Leer un elemento de un bloc compartido donde eres lector o colaborador. Microsoft exige acceso a todos los blocs que puedes leer." + resourceKinds.es,
    ja: "閲覧者または共同作成者として共有されたノートブックが対象です。Microsoft は閲覧可能な全ノートブックの読み取り権限を要求します。" + resourceKinds.ja,
  },
});

independent({ en: "Check upcoming reminders", es: "Consultar recordatorios", ja: "リマインダーを確認" }, {
  "calendar.personal.reminders": {
    es: "Ver los asuntos y horarios de tus eventos y cuándo están previstos los recordatorios, en periodos de hasta 31 días.",
    ja: "最大 31 日間の自分の予定の件名と開始・終了時刻、リマインダーの設定時刻を確認します。",
  },
});

independent({ en: "Read a shared primary calendar", es: "Consultar un calendario principal compartido", ja: "共有された既定の予定表を確認" }, {
  "calendar.shared.lookup": {
    es: "Verificar a una persona por su correo exacto. Microsoft exige acceso a todos los perfiles de la organización. El acceso a su calendario se comprueba aparte.",
    ja: "メールアドレスが完全に一致する組織内メンバーを確認します。Microsoft は全員のプロフィールの読み取り権限を要求します。予定表へのアクセスは別途確認します。",
  },
  "calendar.shared.primary": {
    es: "Ver el nombre del calendario principal compartido y si Outlook permite acceder a elementos privados. Aquí se excluyen los eventos privados.",
    ja: "共有された既定の予定表の名前と、Outlook で非公開の予定の閲覧が許可されているかを確認します。ここでは非公開の予定は取得しません。",
  },
  "calendar.shared.events": {
    es: "Leer asuntos y horarios de eventos y series del calendario principal compartido. Se excluyen los eventos privados, personales y confidenciales.",
    ja: "共有された既定の予定表から単発と定期の予定の件名と日時を読み取ります。非公開、個人用、社外秘の予定は除外します。",
  },
  "calendar.shared.view": {
    es: "Ver los asuntos y horarios del calendario principal compartido de un miembro durante un máximo de 31 días. Se excluyen eventos privados, personales y confidenciales.",
    ja: "組織のメンバーから共有された既定の予定表で最大 31 日分の件名と日時を確認します。非公開、個人用、社外秘の予定は除外します。",
  },
  "calendar.shared.instances": {
    es: "Ver los asuntos y horarios de las repeticiones y excepciones de una serie del calendario principal compartido durante un máximo de 31 días. Se excluyen eventos privados, personales y confidenciales.",
    ja: "共有された既定の予定表で、選んだ定期的な予定と例外の件名と日時を最大 31 日分確認します。非公開、個人用、社外秘の予定は除外します。",
  },
  "calendar.shared.event": {
    es: "Leer asunto, horario y disponibilidad de un evento del calendario principal compartido. Se excluyen los eventos privados, personales y confidenciales.",
    ja: "共有された既定の予定表から予定 1 件の件名、日時、空き状況を読み取ります。非公開、個人用、社外秘の予定は除外します。",
  },
});

independent({ en: "Check a colleague’s profile", es: "Consultar el perfil de un colega", ja: "同僚のプロフィールを確認" }, {
  "people.directory.member": {
    es: "Verificar a un miembro activo por su correo de trabajo exacto. Microsoft exige acceso a todos los perfiles. Los contactos compartidos requieren otro permiso.",
    ja: "職場のメールアドレスが完全に一致する有効なメンバーを確認します。Microsoft は全員のプロフィールの読み取り権限を要求します。共有連絡先には別の許可が必要です。",
  },
  "people.colleague.manager": {
    es: "Ver el nombre y correo del responsable directo del colega seleccionado.",
    ja: "選択した同僚の直属の上司の名前とメールアドレスを確認します。",
  },
  "people.colleague.directReports": {
    es: "Ver los nombres y correos de quienes dependen directamente del colega seleccionado.",
    ja: "選択した同僚の直属の部下の名前とメールアドレスを確認します。",
  },
  "people.colleague.photo": {
    en: "An administrator must approve access to user and group photos. Only the selected colleague’s photo dimensions are returned.",
    es: "Un administrador debe aprobar el acceso a las fotos de usuarios y grupos. Solo se devuelven las dimensiones de la foto del colega seleccionado.",
    ja: "ユーザーとグループのプロフィール写真の読み取りには管理者の同意が必要です。選択した同僚の写真の縦横のサイズだけを返します。",
  },
  "people.colleague.skills": {
    es: "Ver aptitudes y niveles de dominio del perfil de trabajo del colega seleccionado.",
    ja: "選択した同僚の職場のプロフィールからスキルと習熟度を確認します。",
  },
  "people.colleague.languages": {
    es: "Ver nombres y etiquetas de idiomas del perfil de trabajo del colega seleccionado.",
    ja: "選択した同僚の職場のプロフィールから言語名と言語タグを確認します。",
  },
  "people.colleague.positions": {
    es: "Ver los cargos y empresas del colega seleccionado y cuáles figuran como actuales.",
    ja: "選択した同僚の役職と勤務先、現職かどうかを確認します。",
  },
  "people.colleague.projects": {
    es: "Ver nombres de proyectos del perfil de trabajo del colega seleccionado.",
    ja: "選択した同僚の職場のプロフィールからプロジェクト名を確認します。",
  },
  "people.colleague.certifications": {
    es: "Ver nombres, fechas y emisores de las certificaciones del colega seleccionado.",
    ja: "選択した同僚の認定資格の名称、発行日と発行元を確認します。",
  },
  "people.colleague.education": {
    es: "Ver los nombres de centros de estudios y programas académicos del colega seleccionado.",
    ja: "選択した同僚の学校名と教育課程名を確認します。",
  },
  "people.colleague.publications": {
    es: "Ver títulos, fechas y editoriales de las publicaciones del colega seleccionado.",
    ja: "選択した同僚の出版物のタイトル、日付と出版社を確認します。",
  },
  "people.colleague.awards": {
    es: "Ver nombres, fechas y entidades que otorgaron los premios del colega seleccionado.",
    ja: "選択した同僚の受賞歴の名称、日付と授与団体を確認します。",
  },
  "people.colleague.patents": {
    es: "Ver títulos de patentes, fechas de concesión y solicitudes pendientes del colega seleccionado.",
    ja: "選択した同僚の特許の名称、登録日と出願中かどうかを確認します。",
  },
});

independent({ en: "Read shared contacts", es: "Consultar contactos compartidos", ja: "共有連絡先を確認" }, {
  "people.shared.folder": {
    es: "Comprobar el acceso a una carpeta de contactos del miembro seleccionado mediante un identificador conocido. Solo se devuelve una referencia protegida.",
    ja: "選択したメンバーの連絡先フォルダーへのアクセスを既知の ID で確認します。保護された参照だけを返します。",
  },
  "people.shared.contacts": {
    es: "Ver nombres y empresas de contactos de la carpeta compartida verificada del miembro seleccionado.",
    ja: "選択したメンバーの確認済み共有フォルダーから連絡先の名前と会社名を表示します。",
  },
  "people.shared.contact": {
    es: "Leer nombre, empresa, cargo, correos y teléfonos de trabajo de un contacto compartido.",
    ja: "共有連絡先 1 件の名前、会社名、役職、メールアドレス、勤務先の電話番号を確認します。",
  },
});

independent({ en: "Check my Planner activity", es: "Ver mi actividad en Planner", ja: "自分の Planner の利用状況を確認" }, {
  "tasks.planner.personalActivity": {
    es: "Contar las referencias a favoritos devueltas y ver las horas de acceso registradas por las aplicaciones en las últimas 24 horas. El historial puede estar incompleto.",
    ja: "取得できたお気に入りの参照数と、過去 24 時間にアプリが記録したアクセス時刻を確認します。すべての履歴が含まれるとは限りません。",
  },
});

const profileEntries = {
  account: {
    es: "Consultar el código de país y la categoría de cuenta de tu perfil de trabajo.",
    ja: "職場のプロフィールにある国コードとアカウントの種類を確認します。",
  },
  addresses: {
    es: "Ver etiquetas y tipos de dirección, ciudades, provincias y países o regiones. Puede incluir la ubicación de tu domicilio.",
    ja: "住所のラベル、種類、市区町村、都道府県、国または地域を確認します。自宅の所在地が含まれる場合があります。",
  },
  anniversaries: {
    es: "Consultar fechas y tipos de aniversarios de tu perfil, incluidas fechas personales como tu cumpleaños.",
    ja: "プロフィールの記念日の日付と種類を確認します。誕生日など個人的な日付が含まれる場合があります。",
  },
  notes: {
    es: "Leer títulos de notas de tu perfil de trabajo. El texto de las notas se omite.",
    ja: "職場のプロフィールからメモのタイトルを読み取ります。本文は取得しません。",
  },
  webAccounts: {
    es: "Ver nombres de servicios web de tu perfil. Se omiten los identificadores de cuenta y enlaces.",
    ja: "プロフィールにあるウェブサービス名を確認します。アカウント ID とリンクは取得しません。",
  },
  websites: {
    es: "Ver nombres de sitios web de tu perfil. Se omiten los enlaces y descripciones.",
    ja: "プロフィールにあるウェブサイト名を確認します。リンクと説明文は取得しません。",
  },
};
const profileEntry = { en: "Read my profile entries", es: "Consultar datos de mi perfil", ja: "自分のプロフィール項目を確認" };
const visibility = {
  es: "Ver el público registrado y la hora de modificación del dato seleccionado. Esto no identifica a las personas que lo han visto.",
  ja: "選択した項目に設定された公開範囲と更新日時を確認します。実際に閲覧した人は特定できません。",
};
for (const [key, impact] of Object.entries(profileEntries)) {
  const id = "people.profile." + key;
  independent(profileEntry, { [id]: impact, [id + ".visibility"]: visibility });
}

const selectors = {
  names: ["nombres para mostrar", "表示名"],
  emails: ["tipos de correo, sin direcciones", "メールの種類のみ（アドレスは除外）"],
  phones: ["tipos de teléfono, sin números", "電話の種類のみ（番号は除外）"],
  positions: ["cargos", "役職"],
  education: ["nombres de centros educativos", "学校名"],
  projects: ["nombres de proyectos", "プロジェクト名"],
  certifications: ["nombres de certificaciones", "認定資格の名称"],
  awards: ["nombres de premios", "受賞名"],
  interests: ["nombres de intereses", "興味や関心の項目名"],
  patents: ["títulos de patentes", "特許の名称"],
  publications: ["títulos de publicaciones", "出版物のタイトル"],
  skills: ["nombres de aptitudes", "スキル名"],
  languages: ["nombres de idiomas", "言語名"],
} as const;
for (const [key, [es, ja]] of Object.entries(selectors)) {
  const id = "people.profile." + key;
  independent(profileEntry, {
    [id + ".select"]: {
      es: "Consultar " + es + " de tu perfil y devolver una referencia protegida por cada registro.",
      ja: "プロフィールの" + ja + "を確認し、各項目の保護された参照を返します。",
    },
    [id + ".visibility"]: visibility,
  });
}
independent({ en: "Check contact status", es: "Ver el estado de los contactos", ja: "連絡先の状態を確認" }, {
  "people.contacts.followUp": {
    es: "Ver la marca de seguimiento y la fecha de vencimiento de un contacto de la carpeta predeterminada.",
    ja: "既定フォルダーの連絡先 1 件のフォローアップ フラグと期限を確認します。",
  },
  "people.contacts.folderFollowUp": {
    es: "Ver la marca de seguimiento y la fecha de vencimiento de un contacto de la carpeta personalizada seleccionada.",
    ja: "選択したカスタムフォルダーの連絡先 1 件のフォローアップ フラグと期限を確認します。",
  },
  "people.suggestions.favorites": {
    es: "Ver nombres, tipos de buzón y marcas de favorito de personas y grupos sugeridos. Algunos favoritos pueden no aparecer.",
    ja: "候補となる人とグループの名前、メールボックスの種類、お気に入りの設定を確認します。すべてのお気に入りが含まれるとは限りません。",
  },
});

const deltaTime = {
  es: " Las referencias de seguimiento solo se pueden comparar en la misma consulta, durante un máximo de 10 minutos.",
  ja: "追跡用の印は同じ照会の続きでのみ比較でき、最長 10 分で失効します。",
};
independent({ en: "Track Outlook changes", es: "Seguir cambios de Outlook", ja: "Outlook の変更を確認" }, {
  "mail.folders.delta": {
    es: "Ver nombres, relaciones entre carpetas y eliminaciones desde la última consulta." + deltaTime.es,
    ja: "前回の確認以降のフォルダー名、親子関係、削除を確認します。" + deltaTime.ja,
  },
  "mail.messages.delta": {
    es: "Ver cambios de asunto, estado de lectura y borradores de una carpeta. Una desaparición puede deberse a un traslado." + deltaTime.es,
    ja: "フォルダー内の件名や既読・下書き状態の変更を確認します。削除として表示されても、別のフォルダーへの移動の場合があります。" + deltaTime.ja,
  },
  "mail.notes.delta": {
    es: "Ver títulos, fechas de modificación y eliminaciones de notas de Outlook desde la última consulta." + deltaTime.es,
    ja: "前回の確認以降の Outlook メモのタイトル、更新日時と削除を確認します。" + deltaTime.ja,
  },
});

independent({ en: "Check my Microsoft 365 groups", es: "Ver mis grupos de Microsoft 365", ja: "自分の Microsoft 365 グループを確認" }, {
  "mail.groups.summary": {
    es: "Ver el nombre y la visibilidad actuales de un grupo de Microsoft 365 al que perteneces directamente.",
    ja: "自分が直接所属する Microsoft 365 グループの現在の名前と公開範囲を確認します。",
  },
  "mail.groups.members": {
    es: "Ver los nombres visibles de usuarios que pertenecen directamente al grupo. Pueden faltar nombres. Se excluyen las identidades de aplicaciones.",
    ja: "グループに直接所属するユーザーの公開されている名前を表示します。名前が取得できない場合があります。アプリの ID は除外します。",
  },
  "mail.groups.owners": {
    es: "Ver los nombres visibles de los usuarios propietarios del grupo. Algunos grupos no muestran propietarios. Se excluyen las identidades de aplicaciones.",
    ja: "グループ所有者のうち公開されているユーザー名を表示します。所有者が表示されない場合があります。アプリの ID は除外します。",
  },
  "mail.groups.memberships": {
    en: "List names of Microsoft 365 groups you belong to directly. An administrator must approve access to memberships and basic details for all groups you can access.",
    es: "Ver nombres de grupos de Microsoft 365 a los que perteneces directamente. Un administrador debe aprobar el acceso a los miembros y datos básicos de todos los grupos a los que tienes acceso.",
    ja: "自分が直接所属する Microsoft 365 グループの名前を表示します。アクセス可能な全グループの所属情報と基本情報の読み取りには管理者の同意が必要です。",
  },
});

const groupMail = {
  conversations: {
    es: "Ver asuntos, horas de entrega e indicadores de adjuntos de las conversaciones de un grupo.",
    ja: "グループの会話の件名、配信日時、添付ファイルの有無を確認します。",
  },
  threads: {
    es: "Ver asuntos, horas de entrega e indicadores de adjuntos de los hilos de un grupo.",
    ja: "グループ内のスレッドの件名、配信日時、添付ファイルの有無を確認します。",
  },
  thread: {
    es: "Ver asunto, última entrega, bloqueo y si hay adjuntos en un hilo del grupo.",
    ja: "グループ内のスレッド 1 件の件名、最終配信日時、ロック状態、添付ファイルの有無を確認します。",
  },
  posts: {
    es: "Ver fechas de publicaciones y si hay adjuntos en un hilo. El texto y los participantes se omiten.",
    ja: "スレッドの投稿日時と添付ファイルの有無を確認します。本文と参加者は取得しません。",
  },
  post: {
    es: "Ver fechas, categorías y si hay adjuntos en una publicación del grupo.",
    ja: "グループの投稿 1 件の日時、分類項目、添付ファイルの有無を確認します。",
  },
  attachments: {
    es: "Ver nombres, tipos, tamaños y si los adjuntos de una publicación están insertados. Se omite el contenido.",
    ja: "投稿の添付ファイルの名前、種類、サイズ、埋め込みの有無を確認します。内容は取得しません。",
  },
  conversationThreads: {
    es: "Ver asuntos, últimas entregas e indicadores de adjuntos de los hilos de una conversación seleccionada.",
    ja: "選択した会話のスレッドの件名、最終配信日時、添付ファイルの有無を確認します。",
  },
  conversationThread: {
    es: "Ver asunto, última entrega, bloqueo y si hay adjuntos en un hilo de la conversación seleccionada.",
    ja: "選択した会話のスレッド 1 件の件名、最終配信日時、ロック状態、添付ファイルの有無を確認します。",
  },
  conversationPosts: {
    es: "Ver fechas de publicaciones y si hay adjuntos en un hilo de la conversación seleccionada.",
    ja: "選択した会話内のスレッドの投稿日時と添付ファイルの有無を確認します。",
  },
  conversationPost: {
    es: "Ver fechas, categorías y si hay adjuntos en una publicación del hilo de la conversación seleccionada.",
    ja: "選択した会話とスレッドの投稿 1 件の日時、分類項目、添付ファイルの有無を確認します。",
  },
  conversationAttachments: {
    es: "Ver nombres, tipos, tamaños y si los adjuntos están insertados en una publicación del hilo de la conversación seleccionada. Se omite el contenido.",
    ja: "選択した会話とスレッドの投稿の添付ファイルの名前、種類、サイズ、埋め込みの有無を確認します。内容は取得しません。",
  },
};
for (const [key, impact] of Object.entries(groupMail)) {
  independent({ en: "Read group mail", es: "Consultar correo de grupo", ja: "グループのメールを確認" }, {
    ["mail.groups." + key]: impact,
  });
}

const plannerAccess = {
  membershipPlans: { es: "Ver títulos y fechas de creación de planes básicos tras comprobar tu pertenencia directa al grupo de Microsoft 365.", ja: "Microsoft 365 グループに直接所属することを確認後、基本プランの名前と作成日を表示します。" },
  groupPlans: { es: "Consultar títulos y fechas de creación de planes básicos del grupo de un equipo al que perteneces.", ja: "参加チームのグループにある基本プランの名前と作成日を表示します。" },
  groupPlanDelta: { es: "Ver cambios en planes básicos del grupo de un equipo al que perteneces, incluidas las eliminaciones.", ja: "参加チームのグループにある基本プランの変更と削除を表示します。" },
  channelPlans: { es: "Ver títulos y fechas de creación de planes básicos de un canal compartido de Teams.", ja: "Teams の共有チャネルにある基本プランの名前と作成日を表示します。" },
  unifiedPlans: { es: "Ver nombres de planes de Planner Unified asociados a tu cuenta.", ja: "自分のアカウントに関連付けられた Planner Unified プランの名前を表示します。" },
  unifiedAssigned: { es: "Consultar nombres y estados de las tareas de Planner Unified que tienes asignadas.", ja: "自分に割り当てられた Planner Unified タスクの名前と状態を表示します。" },
  unifiedGroupPlans: { es: "Ver nombres de planes de Planner Unified del grupo de un equipo al que perteneces.", ja: "参加チームのグループにある Planner Unified プランの名前を表示します。" },
  unifiedChannelPlans: { es: "Ver nombres de planes de Planner Unified de un canal de un equipo al que perteneces.", ja: "参加チームのチャネルにある Planner Unified プランの名前を表示します。" },
  unifiedPlan: { es: "Consultar nombre, hora de modificación y disponibilidad de chat de un plan de Planner Unified.", ja: "Planner Unified プランの名前、変更日時、チャットの利用可否を確認します。" },
  unifiedBuckets: { es: "Ver nombres y horas de modificación de depósitos de un plan de Planner Unified.", ja: "Planner Unified プランのバケット名と変更日時を表示します。" },
  unifiedTasks: { es: "Ver nombres y estados de tareas de un plan de Planner Unified.", ja: "Planner Unified プランのタスク名と状態を表示します。" },
  unifiedTask: { es: "Ver estado, progreso, prioridad y hora de finalización de una tarea de Planner Unified.", ja: "Planner Unified タスクの状態、進捗、優先度、完了日時を表示します。" },
};
for (const [name, impact] of Object.entries(plannerAccess)) {
  individual.set("tasks.planner." + name, {
    separate: true,
    title: { en: "Team and Unified plans", es: "Planes de equipo y de Unified", ja: "チームと Unified のプラン" },
    impact,
  });
}

const eventAttachments = {
  es: "Ver nombres, tipos y tamaños de los adjuntos del evento y si están insertados. No se incluye el contenido.",
  ja: "予定の添付ファイルの名前、種類、サイズと埋め込みの有無を確認します。ファイルの内容は取得しません。",
};
const inlineItems = {
  es: "Ver referencias protegidas de los elementos insertados. Se excluyen los archivos y enlaces.",
  ja: "埋め込み項目の保護された参照を表示します。ファイルの内容とリンクは含みません。",
};
const actionImpacts = new Map<string, Topic["impact"]>([
  ["sharepoint.taxonomy.groupTerm", {
    en: "Read one term’s labels and dates in its original site, group and set. Microsoft requires access to the organization’s term stores.",
    es: "Ver las etiquetas y fechas de un término en su sitio, grupo y conjunto originales. Microsoft exige acceso a los almacenes de términos de la organización.",
    ja: "元のサイト、グループ、用語セットにある用語 1 件のラベルと日時を確認します。Microsoft は組織の用語ストアの読み取り権限を要求します。",
  }],
  ["calendar.personal.attachments", eventAttachments],
  ["calendar.personal.namedAttachments", eventAttachments],
  ["calendar.groups.attachments", eventAttachments],
  ["calendar.groups.calendars", {
    es: "Ver nombres y colores de otros calendarios que has creado y puedes compartir en este grupo.",
    ja: "このグループ内で自分が作成して共有できる追加の予定表の名前と色を確認します。",
  }],
  ["calendar.groups.calendar", {
    es: "Ver el nombre y color de un calendario adicional de este grupo.",
    ja: "このグループ内の追加の予定表 1 件の名前と色を確認します。",
  }],
  ["calendar.groups.view", {
    es: "Ver asuntos y horarios de eventos y excepciones de un calendario propio del grupo durante un máximo de 31 días.",
    ja: "グループ内の自分の予定表にある予定や例外の件名と日時を最長 31 日分確認します。",
  }],
  ["calendar.groups.instances", {
    es: "Ver repeticiones y excepciones de una serie durante un máximo de 31 días. Se omiten las canceladas.",
    ja: "定期的な予定とその例外を最長 31 日分確認します。キャンセルされた予定は含みません。",
  }],
  ["calendar.work.occurrences", {
    es: "Ver horarios y tipos de lugar de trabajo durante un máximo de 31 días. Se omite el edificio y el puesto concreto.",
    ja: "勤務時間と勤務場所の種類を最長 31 日分確認します。建物や座席は含みません。",
  }],
  ["calendar.groups.events", {
    es: "Ver asuntos y horarios de eventos individuales y series de un calendario propio del grupo.",
    ja: "グループ内の自分の予定表にある単発の予定と定期的な予定の件名や日時を確認します。",
  }],
  ["calendar.groups.event", {
    es: "Ver el asunto, horario, repetición, avisos y tu respuesta a un evento de un calendario propio del grupo.",
    ja: "グループ内の自分の予定表にある予定 1 件の件名、日時、繰り返し、通知と自分の応答を確認します。",
  }],
  ["calendar.work.visibility", {
    es: "Consultar el nivel de detalle que se puede compartir sobre tu lugar de trabajo. No se incluye la ubicación.",
    ja: "勤務場所について共有できる情報の範囲を確認します。勤務場所自体は取得しません。",
  }],
  ["calendar.places.roomLists", {
    es: "Ver nombres y direcciones de correo de las listas de salas de tu organización.",
    ja: "組織内の会議室一覧の名前とメールアドレスを確認します。",
  }],
  ["tasks.todo.taskDelta", {
    es: "Consultar cambios y eliminaciones de tareas de una lista de To Do, incluidos títulos, estado, importancia y última modificación.",
    ja: "To Do リスト内のタスクの変更と削除を確認します。タイトル、状態、重要度と最終更新日時が含まれます。",
  }],
  ["tasks.planner.bucketDelta", {
    es: "Consultar cambios de nombre y eliminaciones de depósitos de un plan de Planner.",
    ja: "Planner プランのバケットの名前の変更と削除を確認します。",
  }],
  ["tasks.planner.usageRights", {
    es: "Ver si el plan tiene una etiqueta de confidencialidad y qué usos indica Planner que están permitidos. Esto no concede acceso ni permisos adicionales.",
    ja: "プランの秘密度ラベルの有無と Planner が示す利用上の権限を確認します。アクセスや追加の権限は付与されません。",
  }],
  ["tasks.planner.goal", {
    es: "Consultar el nombre, el estado, la prioridad y las fechas de un objetivo de Planner.",
    ja: "Planner の目標 1 件の名前、状態、優先度と日付を確認します。",
  }],
  ["sharepoint.pages.position", {
    es: "Ver en qué sección y columna de la página está un elemento web y si está en la barra lateral.",
    ja: "Web パーツがページ内のどのセクションと列にあるか、サイドバー内にあるかを確認します。",
  }],
  ["excel.drive.worksheets", listedSheet],
  ["excel.drive.worksheet", listedSheet],
  ["excel.drive.tables", listedTable],
  ["excel.drive.table", listedTable],
  ["excel.drive.range", {
    en: "Choose a workbook from your work OneDrive file list. Read values, displayed text, number formats and stored formulas as text. Up to 100 rows, 100 columns and 2,500 cells in total. Oversized results return nothing. Microsoft requires Files.ReadWrite, which can modify files. The session ends without saving.",
    es: "Selecciona un libro de tu lista de archivos. " + gridAccess.es,
    ja: "自分のファイル一覧からブックを選択します。" + gridAccess.ja,
  }],
  ["excel.worksheet.usedRange.get", gridAccess],
  ["excel.worksheet.range.get", gridAccess],
  ["excel.table.rows.list", {
    es: "Leer valores de las primeras 10 filas y hasta 100 columnas de una tabla. Si el contenido no cabe en un resultado, no se devuelve nada. " + workbookAccess.es,
    ja: "テーブルの先頭から最大 10 行、100 列までのセルの値を取得します。1 回で返せない場合は何も返しません。" + workbookAccess.ja,
  }],
  ["teams.chatViews", {
    es: "Ver el tipo, la última actualización y si cada chat está oculto en tu lista.",
    ja: "各チャットの種類、最終更新日時、自分の一覧で非表示かどうかを確認します。",
  }],
  ["teams.pinnedMessages", {
    es: "Ver referencias protegidas de los mensajes anclados en el chat seleccionado. Leer el texto requiere un permiso independiente.",
    ja: "選択したチャットでピン留めされたメッセージの保護された参照を確認します。本文の取得には別の許可が必要です。",
  }],
  ["teams.chatMember", {
    en: "Show a chat member’s name and roles. Checking their presence or teams requires separate permission.",
    es: "Ver el nombre y los roles de un miembro del chat. Para consultar su presencia o sus equipos se requiere un permiso independiente.",
    ja: "チャット参加者の名前と役割を表示します。プレゼンスや所属チームの確認には別途許可が必要です。",
  }],
  ["teams.chatHosted", inlineItems],
  ["teams.postHosted", inlineItems],
  ["teams.replyHosted", inlineItems],
  ["people.profile.names", {
    es: "Ver nombres para mostrar y etiquetas de idioma de tu perfil de trabajo.",
    ja: "職場のプロフィールの表示名と言語タグを確認します。",
  }],
  ["people.profile.positions", {
    es: "Consultar puestos, empresas y cuáles figuran como actuales en tu perfil de trabajo.",
    ja: "職場のプロフィールにある役職、勤務先と現職かどうかを確認します。",
  }],
  ["people.profile.education", {
    es: "Consultar nombres de centros de estudios y programas académicos de tu perfil de trabajo.",
    ja: "職場のプロフィールにある学校名と教育課程名を確認します。",
  }],
  ["people.profile.certifications", {
    es: "Consultar nombres, fechas y emisores de las certificaciones de tu perfil de trabajo.",
    ja: "職場のプロフィールにある認定資格の名称、発行日と発行元を確認します。",
  }],
  ["people.profile.awards", {
    es: "Consultar nombres, fechas y entidades que otorgaron los premios de tu perfil de trabajo.",
    ja: "職場のプロフィールにある受賞歴の名称、日付と授与団体を確認します。",
  }],
  ["people.profile.patents", {
    es: "Consultar títulos de patentes, fechas y si están pendientes en tu perfil de trabajo.",
    ja: "職場のプロフィールにある特許の名称、日付と出願中かどうかを確認します。",
  }],
  ["people.profile.publications", {
    es: "Consultar títulos, fechas y editoriales de las publicaciones de tu perfil de trabajo.",
    ja: "職場のプロフィールにある出版物のタイトル、日付と出版社を確認します。",
  }],
  ["people.reporting.directReports", {
    es: "Ver los nombres y correos de quienes dependen de ti. Microsoft exige acceso a los datos básicos de los perfiles de toda la organización.",
    ja: "直属の部下の名前とメールアドレスを表示します。Microsoft は組織全体のプロフィールの基本情報を読み取る権限を要求します。",
  }],
  ["mail.shared.lookup", {
    es: "Verificar el nombre y la dirección exacta de correo de una persona de tu organización. Microsoft exige acceso a todos los perfiles. La búsqueda no concede acceso a su bandeja de entrada.",
    ja: "組織内の 1 人を完全一致のメールアドレスで検索し、名前とアドレスを確認します。Microsoft は全ユーザーのプロフィールを読み取る権限を要求します。検索だけでは受信トレイにアクセスできません。",
  }],
  ["mail.shared.messages", {
    es: "Ver los asuntos, categorías y marcas de seguimiento de los mensajes en la bandeja de entrada delegada del miembro seleccionado. No se incluye el cuerpo.",
    ja: "選択したメンバーの代理アクセス先の受信トレイで、メッセージの件名、分類項目とフラグを確認します。本文は取得しません。",
  }],
  ["mail.shared.message", {
    es: "Consultar el asunto, categorías, marca, estado de lectura, estado de borrador y presencia de adjuntos de un mensaje de la bandeja de entrada delegada. No se incluye el cuerpo.",
    ja: "代理アクセス先の受信トレイのメッセージ 1 件の件名、分類項目、フラグ、既読・未読、下書きかどうか、添付の有無を確認します。本文は取得しません。",
  }],
  ["mail.folders.operation", {
    es: "Consultar el estado actual de una operación de la carpeta de correo seleccionada.",
    ja: "選択したメールフォルダーの操作 1 件の現在の状態を確認します。",
  }],
  ["mail.attachments.get", {
    es: "Ver el nombre, tipo, tamaño y fecha de modificación de un adjunto y si está insertado en el mensaje. No se descarga su contenido.",
    ja: "添付ファイルの名前、種類、サイズ、更新日時と本文内への埋め込みの有無を確認します。内容はダウンロードしません。",
  }],
  ["mail.folders.messages", {
    es: "Ver los asuntos de los mensajes de una carpeta, si se han leído y si son borradores. No se incluye el cuerpo.",
    ja: "フォルダー内のメッセージの件名、既読・未読、下書きかどうかを確認します。本文は取得しません。",
  }],
  ["mail.folders.message", {
    es: "Ver el asunto y las categorías de un mensaje de una carpeta, si se ha leído y si es un borrador. No se incluye el cuerpo.",
    ja: "フォルダー内の 1 件のメッセージの件名、分類項目、既読・未読、下書きかどうかを確認します。本文は取得しません。",
  }],
]);

for (const family of ["meetings.webinars.", "meetings.townhalls."]) {
  const session = {
    es: "Ver asunto, horario y configuración de grabación y transcripción de sesiones. No incluye grabaciones ni transcripciones.",
    ja: "セッションの件名、日時、録画と文字起こしの設定を確認します。録画や文字起こしの内容は取得しません。",
  };
  const report = {
    es: "Ver las horas de inicio y fin y el número de participantes de una sesión que organizas o coorganizas.",
    ja: "主催または共同主催するセッションの開始・終了時刻と参加者数を確認します。",
  };
  actionImpacts.set(family + "session", session);
  actionImpacts.set(family + "sessions", session);
  actionImpacts.set(family + "attendanceReport", report);
  actionImpacts.set(family + "attendanceReports", report);
  actionImpacts.set(family + "attendanceRecords", {
    es: "Ver nombres, roles, horas de entrada y salida y duración de la asistencia a una sesión que organizas o coorganizas.",
    ja: "主催または共同主催するセッションの参加者名、役割、入退室の時刻と合計出席時間を取得します。",
  });
  actionImpacts.set(family + "presenters", {
    es: "Ver los nombres, empresas y cargos de los presentadores del evento.",
    ja: "イベントの発表者の氏名、勤務先、役職を確認します。",
  });
  actionImpacts.set(family + "registrationSettings", {
    es: "Consultar capacidad, aprobación y lista de espera del registro. No incluye el enlace de registro.",
    ja: "登録の定員、承認、キャンセル待ちの設定を確認します。登録リンクは取得しません。",
  });
  actionImpacts.set(family + "registrationQuestions", {
    es: "Ver las preguntas de registro y las opciones de respuesta, sin las respuestas de los asistentes.",
    ja: "登録時の質問と選択肢を確認します。参加者の回答は取得しません。",
  });
}

export function programLabels(right: Right): Text {
  const { id } = right;
  const topic = id.endsWith(".programs") && topics.get(id.slice(0, -".programs".length));
  if (!topic) throw new Error("Unreviewed program topic");
  const { en, es, ja } = topic.title;
  return {
    en: "Run JavaScript · " + localizedGroup(right, "en") + " · " + en,
    es: "Ejecutar JavaScript · " + localizedGroup(right, "es") + " · " + es,
    ja: "JavaScript を実行 · " + localizedGroup(right, "ja") + " · " + ja,
  };
}

function withReference(impact: Text): Text {
  return {
    en: impact.en + " Results identify the item with a temporary reference instead of its Microsoft ID.",
    es: impact.es + " Los resultados identifican el elemento mediante una referencia temporal en lugar de su identificador de Microsoft.",
    ja: impact.ja + "項目の識別には Microsoft の ID の代わりに一時参照を返します。",
  };
}

// A notebook name, a section and a page title have different exposure.
// Use only the explicit selectors that can establish the requested location.
const noteAccess = {
  groups: {
    title: { en: "Notebooks in a group", es: "Blocs de un grupo", ja: "グループのノートブック" },
    source: {
      en: "Only in one Microsoft 365 group you belong to directly.",
      es: "Solo en un grupo de Microsoft 365 del que eres miembro directo.",
      ja: "自分が直接所属する Microsoft 365 グループ 1 つに限ります。",
    },
  },
  sites: {
    title: { en: "Notebooks on a site", es: "Blocs de un sitio", ja: "サイトのノートブック" },
    source: {
      en: "Only on one verified SharePoint site in your organization.",
      es: "Solo en un sitio de SharePoint verificado de tu organización.",
      ja: "組織内で確認済みの SharePoint サイト 1 つに限ります。",
    },
  },
  me: {
    title: { en: "My own and shared notebooks", es: "Mis blocs propios y compartidos", ja: "自分と共有のノートブック" },
    source: {
      en: "This spans your own notebooks and those shared with you.",
      es: "Abarca tus propios blocs y los que se han compartido contigo.",
      ja: "自分のノートブックと自分に共有されたノートブックが対象です。",
    },
  },
};
const noteMetadata = {
  book: {
    en: "See notebook names, sharing status and dates.",
    es: "Ver los nombres, el estado de uso compartido y las fechas de los blocs.",
    ja: "ノートブックの名前、共有状態、日付を確認します。",
  },
  section: {
    en: "See names, parent locations and modification dates.",
    es: "Ver nombres, ubicaciones y fechas de modificación.",
    ja: "名前、上位の場所、更新日を確認します。",
  },
  page: {
    en: "See page titles, notebook and section names and dates. Page bodies and links are excluded.",
    es: "Ver títulos de página, nombres de blocs y secciones y fechas. Se excluyen los enlaces y el cuerpo de la página.",
    ja: "ページのタイトル、ノートブックとセクションの名前、日付を確認します。ページ本文やリンクは含みません。",
  },
};
for (const [key, { title, source }] of Object.entries(noteAccess)) {
  function register(names: string[], data: Text) {
    const impact = {
      en: data.en + " " + source.en + " Microsoft requires access to all notebooks you can read.",
      es: data.es + " " + source.es + " Microsoft exige acceso a todos los blocs que puedes leer.",
      ja: data.ja + source.ja + "Microsoft は閲覧可能なすべてのノートブックへのアクセスを要求します。",
    };
    for (const name of names) {
      const identified = key !== "me" && ["notebooks", "sectionGroups", "sections", "pages", "notebook", "sectionGroup", "section", "page"].includes(name);
      individual.set("onenote." + key + "." + name, { title, separate: true, impact: identified ? withReference(impact) : impact });
    }
  }
  register(["sectionGroups", "sections"], noteMetadata.section);
  register(["pages"], noteMetadata.page);
  if (key !== "me") {
    register(["notebook", "notebooks"], noteMetadata.book);
    register(["notebookGroups", "notebookSections", "childGroups", "groupSections"], noteMetadata.section);
    register(["sectionGroup", "section"], {
      en: "See the name, parent location and dates of creation and modification.",
      es: "Ver el nombre, la ubicación y las fechas de creación y modificación.",
      ja: "名前、上位の場所、作成日と更新日を確認します。",
    });
    register(["sectionPages", "page"], noteMetadata.page);
  }
}
independent(noteAccess.me.title, {
  "onenote.me.recent": {
    en: "See the names of recently accessed notebooks. A request can include notebooks you own. Microsoft requires access to all notebooks you can read.",
    es: "Ver los nombres de los blocs usados recientemente. La consulta puede incluir tus propios blocs. Microsoft exige acceso a todos los blocs que puedes leer.",
    ja: "最近使用したノートブックの名前を確認します。自分が所有するノートブックも指定できます。Microsoft は閲覧可能なすべてのノートブックへのアクセスを要求します。",
  },
});

const termsAccess = {
  en: " Microsoft requires access to the organization’s term stores.",
  es: " Microsoft exige acceso a los almacenes de términos de la organización.",
  ja: "Microsoft は組織の用語ストアへのアクセスを要求します。",
};
const terms = { en: "Global terminology", es: "Terminología global", ja: "グローバル用語" };
function termChoices(prefix: "terms" | "taxonomy", names: string[], data: Text) {
  const title = prefix === "terms" ? terms : topics.get("sharepoint.taxonomy")!.title;
  const impact = { en: data.en + termsAccess.en, es: data.es + termsAccess.es, ja: data.ja + termsAccess.ja };
  for (const name of names) {
    const identified = !["languages", "relations", "termRelations", "branchRelations"].includes(name);
    individual.set("sharepoint." + prefix + "." + name, { title, separate: true, impact: identified ? withReference(impact) : impact });
  }
}
termChoices("terms", ["languages"], {
  en: "See the general term store’s default and available languages.",
  es: "Ver el idioma predeterminado y los idiomas disponibles en el almacén general.",
  ja: "共通用語ストアの既定の言語と使用可能な言語を確認します。",
});
termChoices("terms", ["groups", "group"], {
  en: "Check the name and scope of one global group found by exact name. Site and system groups are excluded.",
  es: "Consultar el nombre y el ámbito de un grupo global por nombre exacto. Se excluyen los grupos del sitio y del sistema.",
  ja: "完全一致で検索したグローバル グループ 1 件の名前と範囲を確認します。サイトとシステムのグループは除外します。",
});
termChoices("terms", ["sets", "set"], {
  en: "See translated set names in the selected global group. An individual set can also show a creation date.",
  es: "Ver los nombres traducidos de los conjuntos del grupo global elegido. Un conjunto individual puede incluir la fecha de creación.",
  ja: "選択したグローバル グループ内のセット名を言語別に確認します。個別のセットには作成日も表示される場合があります。",
});
termChoices("terms", ["terms", "children", "term", "groupTerm"], {
  en: "See labels, languages and available dates within one verified set of the named global group.",
  es: "Ver etiquetas, idiomas y fechas disponibles en un conjunto verificado del grupo global indicado.",
  ja: "指定したグローバル グループの確認済みセット 1 つに限り、ラベル、言語、記録された日付を確認します。",
});
termChoices("terms", ["relations", "termRelations"], {
  en: "See only pin and reuse relationship types within a verified global set. Linked terms are excluded.",
  es: "Ver solo los tipos de relación de fijación y reutilización en un conjunto global verificado. Se excluyen los términos vinculados.",
  ja: "確認済みグローバル セット内の固定と再利用の関係だけを確認します。関連先の用語は含みません。",
});
termChoices("taxonomy", ["branch", "descendant"], {
  en: "See child labels, languages and available dates within the selected site and term set.",
  es: "Ver etiquetas, idiomas y fechas de los términos secundarios del sitio y conjunto elegidos.",
  ja: "選択したサイトと用語セット内の下位用語のラベル、言語、記録された日付を確認します。",
});
termChoices("taxonomy", ["branchRelations"], {
  en: "See only pin and reuse relationship types for one child term in the selected site and set. Linked terms are excluded.",
  es: "Ver solo las relaciones de fijación y reutilización de un término secundario del sitio y conjunto elegidos, sin los términos vinculados.",
  ja: "選択したサイトとセット内の下位用語 1 件の固定と再利用の関係だけを確認します。関連先の用語は含みません。",
});

independent({ en: "Team and channel access", es: "Acceso a equipos y canales", ja: "チームとチャネルへのアクセス" }, {
  "teams.associatedTeams": {
    en: "See team names, including teams hosting a channel shared with you. A result does not prove membership. Microsoft requires access to basic information about all teams.",
    es: "Ver nombres de equipos, incluidos los que alojan canales compartidos contigo. Un resultado no acredita pertenencia. Microsoft exige acceso a los datos básicos de todos los equipos.",
    ja: "自分に共有されたチャネルをホストするチームも含め、名前を確認します。表示されても所属の証明にはなりません。Microsoft は全チームの基本情報へのアクセスを要求します。",
  },
  "teams.myChannelAccess": {
    en: "Check only your own access to one channel in a team you joined. Microsoft requires permission to read all channel memberships.",
    es: "Comprobar solo tu propio acceso a un canal de un equipo al que perteneces. Microsoft exige permiso para leer los miembros de todos los canales.",
    ja: "参加したチームのチャネル 1 件について、自分がアクセスできるかだけを確認します。Microsoft は全チャネルのメンバー情報の読み取りを要求します。",
  },
});
independent({ en: "Chat participants", es: "Participantes del chat", ja: "チャット参加者" }, {
  "teams.myChatMembers": {
    en: "See names and roles, including guests, in one chat chosen from your chat list. Message text is excluded.",
    es: "Ver nombres y roles, incluidos los de invitados, de un chat elegido de tu lista. No se leen los mensajes.",
    ja: "自分のチャット一覧から選んだ 1 件の参加者の名前と役割を確認します。ゲストも含み、メッセージの本文は含みません。",
  },
});
independent({ en: "Sharing in my OneDrive", es: "Uso compartido en mi OneDrive", ja: "自分の OneDrive の共有" }, {
  "files.sharing.status": withReference({
    en: "Check the sharing indicator for one item listed in your work OneDrive. A missing indicator does not prove the item is private.",
    es: "Consultar el indicador de uso compartido de un elemento de la lista de tu OneDrive de trabajo. Su ausencia no garantiza que el elemento sea privado.",
    ja: "職場用 OneDrive の一覧から選択した項目 1 件の共有表示を確認します。表示がなくても非公開とは限りません。",
  }),
  "files.sharing.roles": {
    en: "See available read, write and owner roles for the checked item listed in your work OneDrive, including inherited roles. Results may be partial. Names and links are excluded.",
    es: "Ver roles de lectura, escritura y propietario del elemento verificado en la lista de tu OneDrive de trabajo, incluidos los heredados. Los resultados pueden ser parciales. No se incluyen nombres ni enlaces.",
    ja: "職場用 OneDrive の一覧で確認した項目の読み取り、書き込み、所有者の役割を継承分も含めて確認します。一部しか取得できない場合があります。名前やリンクは含みません。",
  },
});
independent({ en: "To Do attachment content", es: "Contenido adjunto de To Do", ja: "To Do の添付内容" }, {
  "tasks.todo.attachmentText": {
    en: "Read one selected To Do attachment as UTF-8 plain text up to 4 KiB. Links and markup are rejected.",
    es: "Leer un adjunto seleccionado de To Do de hasta 4 KiB como texto sin formato UTF-8. Se rechazan los enlaces y el marcado.",
    ja: "To Do で選択した添付ファイル 1 件を最大 4 KiB の UTF-8 プレーンテキストとして読み取ります。リンクやマークアップは拒否します。",
  },
});
independent({ en: "Planner completion requirements", es: "Requisitos para completar tareas en Planner", ja: "Planner の完了条件" }, {
  "tasks.planner.requirements": {
    en: "See reported approval requirements, checklist titles, required and checked flags, reference labels and types, and modification times for one Basic task. Other requirements may apply.",
    es: "Ver requisitos de aprobación, títulos de la lista, marcas de obligatoriedad y finalización, etiquetas y tipos de referencia y fechas de modificación de una tarea básica. Puede haber otros requisitos.",
    ja: "基本プランのタスク 1 件について、承認の要否、チェックリストの項目名と必須・完了の状態、参照ラベルと種類、更新日時を確認します。ほかの条件がある場合があります。",
  },
});

// These directory reads use a user selected through the chat roster. The
// membership check occurs at issuance, independently of the lookup grant.
const participantReads = new Set(["teams.chatMember", "teams.memberPresence", "teams.participantStatus", "teams.participantTeams"]);
const participantAccess = {
  en: " We check chat membership and require an account in your Microsoft 365 tenant when issuing the reference. Later lookups use that reference for up to 10 minutes without rechecking chat membership.",
  es: " Al emitir la referencia, verificamos que la cuenta pertenezca a tu inquilino de Microsoft 365 y participe en el chat. Las consultas posteriores usan esa referencia durante un máximo de 10 minutos sin volver a comprobar la pertenencia al chat.",
  ja: "参照の発行時に、同じ Microsoft 365 テナントのアカウントであることとチャットへの参加を確認します。その後は最長 10 分間、その参照を使ってチャットへの参加を再確認せずに照会します。",
};

const groupMailAccess = {
  en: " Administrator approval covers a broader set of group conversations. Only selected fields from your groups are available here.",
  es: " El administrador debe aprobar un acceso más amplio a las conversaciones de grupo. Aquí solo se devuelven los datos seleccionados de tus grupos.",
  ja: "グループの会話の幅広い読み取りには管理者の同意が必要です。ここでは所属グループの選択した情報だけを取得します。",
};

// Pass only reviewed, explicitly selected registrations. This module never imports the offline catalog.
export function readChoices(reads: readonly ReadContract[]): readonly ReadChoice[] {
  const seen = new Set<string>();
  return reads.map(contract => {
    if (!isReadContract(contract)) throw new Error("Uncompiled read choice");
    const { operation, right } = contract;
    const section = scopedRead(contract) ?? individual.get(right.id) ?? topics.get(operation.topic);
    if (!section || operation.topic.split(".", 1)[0] !== workload(right) || operation.right !== right.id ||
        operation.effect !== "read" || right.effect !== "read" || seen.has(right.id)) {
      throw new Error("Missing or ambiguous read choice");
    }
    const body = contentProjection(right.id, contract.transport.projection, section.separate);
    seen.add(right.id);
    const copy = actionImpacts.get(right.id) ?? section.impact;
    const access = participantReads.has(right.id) ? participantAccess :
      right.scopes.includes("Group-Conversation.Read.All") ? groupMailAccess : undefined;
    const impact = access ? {
      en: (copy.en ?? right.description) + access.en,
      es: copy.es + access.es,
      ja: copy.ja + access.ja,
    } : copy;
    return Object.freeze({
      ...right, readChoice: Object.freeze({ ...section, impact, content: body, topic: operation.topic, label: operation.label }),
    });
  });
}
