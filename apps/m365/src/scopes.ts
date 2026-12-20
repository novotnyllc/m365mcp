import type { Scope } from "@m365mcp/broker/src/oauth.ts";
import { delegatedScopes } from "@m365mcp/graph/src/catalog.ts";

type Text = readonly [en: string, es: string, ja: string];
export const groups = {
  account: ["Your profile", "Tu perfil", "自分のプロフィール"],
  mail: ["Mail & mailbox settings", "Correo y configuración", "メールとメールボックスの設定"],
  calendar: ["Calendar & rooms", "Calendario y salas", "予定表と会議室"],
  files: ["Files & Excel", "Archivos y Excel", "ファイルと Excel"],
  sharepoint: ["SharePoint", "SharePoint", "SharePoint"],
  people: ["Contacts & directory", "Contactos y directorio", "連絡先とディレクトリ"],
  tasks: ["Tasks", "Tareas", "タスク"],
  teams: ["Teams & chat", "Teams y chat", "Teams とチャット"],
  meetings: ["Online meetings", "Reuniones en línea", "オンライン会議"],
  onenote: ["OneNote & sticky notes", "OneNote y notas rápidas", "OneNote と付箋"],
} as const;
export type Area = keyof typeof groups;
export type Mode = "read" | "shared" | "write" | "send";
type Entry = { area: Area; mode: Mode; text: Text };
const entries = new Map<string, Entry>();

// Presentation only. The Graph catalog defines the available delegated scopes.
function area(key: Area) {
  return (id: string, mode: Mode, ...text: Text) => {
    if (entries.has(id)) throw Error("Duplicate scope description");
    entries.set(id, { area: key, mode, text });
  };
}
area("account")("User.Read", "read", "Sign in and read your profile and basic organization information.", "Iniciar sesión y leer tu perfil y datos básicos de la organización.", "サインインして自分のプロフィールと組織の基本情報を読み取ります。");

const mail = area("mail");
mail("Mail.ReadBasic", "read", "Read basic mail details, excluding bodies, previews, attachments and extended properties.", "Leer datos básicos del correo, sin cuerpo, vista previa, adjuntos ni propiedades extendidas.", "本文、プレビュー、添付ファイル、拡張プロパティを除くメールの基本情報を読み取ります。");
mail("Mail.Read", "read", "Read your mail, including messages and attachments.", "Leer tu correo, incluidos mensajes y adjuntos.", "自分のメールの本文と添付ファイルを読み取ります。");
mail("Mail.Read.Shared", "shared", "Read your mail and mail shared with you, including delegated mailboxes.", "Leer tu correo y el compartido contigo, incluidos buzones delegados.", "自分のメールと共有メール、委任されたメールボックスを読み取ります。");
mail("MailboxSettings.Read", "read", "Read mailbox settings, including automatic replies and rules.", "Leer la configuración del buzón, incluidas respuestas automáticas y reglas.", "自動応答やルールなど、メールボックスの設定を読み取ります。");
mail("Mail.ReadWrite", "write", "Read, create, edit and delete mail. Sending requires a separate permission.", "Leer, crear, editar y eliminar correo. El envío requiere otro permiso.", "メールの読み取り、作成、編集、削除ができます。送信には別の権限が必要です。");
mail("MailboxSettings.ReadWrite", "write", "Read, create, change and delete mailbox settings, including forwarding rules and automatic replies.", "Leer, crear, cambiar y eliminar ajustes del buzón, incluidas reglas de reenvío y respuestas automáticas.", "転送ルールや自動応答など、メールボックスの設定を読み取り、作成、変更、削除できます。");
mail("Mail.Send", "send", "Send email as you, including to external recipients.", "Enviar correo en tu nombre, incluso a destinatarios externos.", "自分の名前で組織外を含む宛先にメールを送信します。");

const calendar = area("calendar");
calendar("Calendars.ReadBasic", "read", "Read basic calendar events, excluding bodies, attachments and extensions.", "Leer datos básicos de eventos, sin cuerpo, adjuntos ni extensiones.", "予定の基本情報を読み取ります。本文、添付ファイル、拡張機能を除きます。");
calendar("Calendars.Read", "read", "Read your calendars and event details.", "Leer tus calendarios y detalles de eventos.", "自分の予定表と予定の詳細を読み取ります。");
calendar("Calendars.Read.Shared", "shared", "Read all calendars you can access, including shared and delegated calendars.", "Leer los calendarios a los que tienes acceso, incluidos los compartidos y delegados.", "共有・委任された予定表を含め、アクセスできるすべての予定表を読み取ります。");
calendar("Place.Read.All", "shared", "Read organization-wide place and meeting room information.", "Leer información de lugares y salas de reunión de toda la organización.", "組織全体の場所と会議室の情報を読み取ります。");
calendar("Calendars.ReadWrite", "write", "Read, create, edit and delete events. Changes may invite or notify attendees.", "Leer, crear, editar y eliminar eventos. Los cambios pueden enviar invitaciones o avisos.", "予定を読み取り、作成、編集、削除できます。参加者に招待や通知が届く場合があります。");

const files = area("files");
files("Files.Read", "read", "Read your files and their contents.", "Leer tus archivos y su contenido.", "自分のファイルとその内容を読み取ります。");
files("Files.ReadWrite", "write", "Read, create, overwrite and delete your files. Some Excel reads also need this permission.", "Leer, crear, sobrescribir y eliminar tus archivos. Algunas consultas de Excel también lo requieren.", "自分のファイルを読み取り、作成、上書き、削除できます。Excel の一部の読み取りにも必要です。");
const sites = area("sharepoint");
sites("Sites.Read.All", "shared", "Read documents and list items across all sites you can access.", "Leer documentos y elementos de listas en todos los sitios a los que tienes acceso.", "アクセスできる全サイトのドキュメントとリスト項目を読み取ります。");
sites("TermStore.Read.All", "shared", "Read all taxonomy groups, sets and terms you can access.", "Leer todos los grupos, conjuntos y términos de taxonomía accesibles.", "アクセスできる用語ストアのグループ、セット、用語を読み取ります。");
sites("Sites.ReadWrite.All", "write", "Read, edit and delete documents and list items across sites, including shared content.", "Leer, editar y eliminar documentos y elementos de listas en los sitios, incluso contenido compartido.", "複数のサイトで共有コンテンツを含むドキュメントやリスト項目を読み取り、編集、削除できます。");

const people = area("people");
people("Contacts.Read", "read", "Read your contacts.", "Leer tus contactos.", "自分の連絡先を読み取ります。");
people("Contacts.Read.Shared", "shared", "Read your contacts and contacts shared with you.", "Leer tus contactos y los compartidos contigo.", "自分の連絡先と共有された連絡先を読み取ります。");
people("People.Read", "read", "Read people ranked by relevance, including contacts and recent correspondents.", "Leer personas ordenadas por relevancia, incluidos contactos e interlocutores recientes.", "連絡先や最近やり取りした相手などを関連度順に読み取ります。");
people("User.ReadBasic.All", "shared", "Read basic profiles across your organization, including names, email and photos.", "Leer perfiles básicos de la organización, incluidos nombres, correo y fotos.", "組織全体の名前、メールアドレス、写真などの基本プロフィールを読み取ります。");
people("User.Read.All", "shared", "Read full user profiles, managers and direct reports across your organization.", "Leer perfiles completos, responsables y subordinados directos de toda la organización.", "組織全体の詳しいユーザー情報、上司、直属の部下を読み取ります。");
people("ProfilePhoto.Read.All", "shared", "Read user and group photos across your organization.", "Leer fotos de usuarios y grupos de toda la organización.", "組織全体のユーザーとグループの写真を読み取ります。");
people("GroupMember.Read.All", "shared", "List groups and read basic details and memberships of groups you can access.", "Enumerar grupos y leer datos básicos y miembros de los grupos accesibles.", "アクセスできるグループを一覧表示し、基本情報とメンバーを読み取ります。");
people("Group-Conversation.Read.All", "shared", "Read conversations in groups you can access.", "Leer conversaciones de grupos a los que tienes acceso.", "アクセスできるグループの会話を読み取ります。");
people("Contacts.ReadWrite", "write", "Read, create, edit and delete your contacts.", "Leer, crear, editar y eliminar tus contactos.", "自分の連絡先を読み取り、作成、編集、削除できます。");

const tasks = area("tasks");
tasks("Tasks.Read", "shared", "Read tasks and task lists, including those shared with you.", "Leer tareas y listas de tareas, incluidas las compartidas contigo.", "共有されたものを含むタスクとタスクリストを読み取ります。");
tasks("Tasks.ReadWrite", "write", "Read, create, edit and delete tasks and lists, including shared ones.", "Leer, crear, modificar y eliminar tareas y listas, incluidas las compartidas.", "共有されたものを含むタスクとリストを読み取り、作成、編集、削除できます。");

const teams = area("teams");
teams("Team.ReadBasic.All", "shared", "Read team names and descriptions.", "Leer nombres y descripciones de equipos.", "チームの名前と説明を読み取ります。");
teams("TeamMember.Read.All", "shared", "Read membership across teams.", "Leer los miembros de los equipos.", "各チームのメンバーを読み取ります。");
teams("Channel.ReadBasic.All", "shared", "Read channel names and descriptions.", "Leer nombres y descripciones de canales.", "チャネルの名前と説明を読み取ります。");
teams("ChannelMember.Read.All", "shared", "Read channel membership.", "Leer los miembros de los canales.", "各チャネルのメンバーを読み取ります。");
teams("ChannelMessage.Read.All", "shared", "Read messages in channels you can access.", "Leer mensajes de los canales accesibles.", "アクセス可能なチャネルのメッセージを読み取ります。");
teams("TeamsTab.Read.All", "shared", "Read tab names and settings across teams, excluding tab contents.", "Leer nombres y configuración de pestañas de los equipos, sin su contenido.", "各チームのタブ名と設定を読み取ります。タブの内容は含みません。");
teams("TeamworkTag.Read", "shared", "Read tags in Teams.", "Leer etiquetas en Teams.", "Teams のタグを読み取ります。");
teams("Presence.Read", "read", "Read your availability, activity, status note, out-of-office message, time zone and location.", "Leer tu disponibilidad, actividad, nota de estado, mensaje de ausencia, zona horaria y ubicación.", "自分の在席状況、活動、ステータスメッセージ、不在通知、タイムゾーン、場所を読み取ります。");
teams("Presence.Read.All", "shared", "Read availability, activity, status, absence, time zone and location across your organization.", "Leer disponibilidad, actividad, estado, ausencia, zona horaria y ubicación de toda la organización.", "組織全体の在席状況、活動、ステータス、不在通知、タイムゾーン、場所を読み取ります。");
teams("Chat.ReadBasic", "read", "Read chat membership and descriptions, excluding messages.", "Leer miembros y descripciones de chats, sin mensajes.", "チャットのメンバーと説明を読み取ります。メッセージは含みません。");
teams("Chat.Read", "read", "Read messages in your individual and group chats.", "Leer mensajes de tus chats individuales y de grupo.", "自分の個人チャットとグループチャットのメッセージを読み取ります。");
teams("Chat.ReadWrite", "write", "Read and change individual and group chats, including posting messages.", "Leer y modificar chats individuales y de grupo, incluido el envío de mensajes.", "個人チャットとグループチャットの読み取り、変更、メッセージ送信ができます。");
teams("ChatMessage.Send", "send", "Send chat messages as you to individuals and groups.", "Enviar mensajes de chat en tu nombre a personas y grupos.", "自分の名前で個人やグループにチャットメッセージを送信します。");
teams("ChannelMessage.Send", "send", "Post messages in channels as you.", "Publicar mensajes en canales en tu nombre.", "自分の名前でチャネルに投稿します。");

const meetings = area("meetings");
meetings("OnlineMeetings.Read", "read", "Read online meeting details.", "Leer detalles de reuniones en línea.", "オンライン会議の詳細を読み取ります。");
meetings("OnlineMeetingArtifact.Read.All", "shared", "Read meeting artifacts such as attendance reports.", "Leer datos de las reuniones, como informes de asistencia.", "出席レポートなど、会議の記録を読み取ります。");
meetings("OnlineMeetingRecording.Read.All", "shared", "Read all online meeting recordings available to you.", "Leer todas las grabaciones de reuniones en línea a tu alcance.", "アクセスできるすべてのオンライン会議の録画を読み取ります。");
meetings("OnlineMeetingTranscript.Read.All", "shared", "Read all online meeting transcripts available to you.", "Leer todas las transcripciones de reuniones en línea a tu alcance.", "アクセスできるすべてのオンライン会議の文字起こしを読み取ります。");
meetings("VirtualEvent.Read", "read", "Read virtual events you created.", "Leer eventos virtuales que has creado.", "自分が作成したバーチャルイベントを読み取ります。");

const notes = area("onenote");
notes("Notes.Read", "read", "Read your OneNote notebooks.", "Leer tus blocs de OneNote.", "自分の OneNote ノートブックを読み取ります。");
notes("Notes.Read.All", "shared", "Read all OneNote notebooks you can access in your organization.", "Leer todos los blocs de OneNote accesibles en la organización.", "組織内でアクセスできるすべての OneNote ノートブックを読み取ります。");
notes("ShortNotes.Read", "read", "Read all sticky notes available to you.", "Leer las notas rápidas a las que tienes acceso.", "アクセスできるすべての付箋を読み取ります。");
notes("ShortNotes.ReadWrite", "write", "Read, create, edit and delete your sticky notes.", "Leer, crear, editar y eliminar tus notas rápidas.", "自分の付箋を読み取り、作成、編集、削除できます。");
notes("Notes.Create", "write", "Read notebook and section titles and create OneNote notebooks, sections and pages.", "Leer títulos de blocs y secciones y crear blocs, secciones y páginas en OneNote.", "OneNote のノートブックとセクションのタイトルを読み取り、ノートブック、セクション、ページを作成できます。");
notes("Notes.ReadWrite", "write", "Read, change and share your OneNote notebooks.", "Leer, modificar y compartir tus blocs de OneNote.", "自分の OneNote ノートブックを読み取り、変更、共有できます。");

export function entry(id: string): Entry {
  const row = entries.get(id);
  if (!row) throw Error("Unknown Graph scope");
  return row;
}

export const scopes: readonly Scope[] = Object.freeze(delegatedScopes.map(id =>
  Object.freeze({ id, label: id, description: entry(id).text[0] })));
