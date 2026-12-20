import assert from 'node:assert/strict';
import test from 'node:test';
import { extraReads } from '@m365mcp/graph/src/registry.ts';
import { operations } from '@m365mcp/graph/src/mail.ts';
import { intent } from '../src/intent.ts';
import { readIntent } from '../src/read-intent.ts';

const reads = new Set([...extraReads.map(read => read.operation), ...operations]
  .filter(op => op.effect === 'read').map(op => op.op));

function preference(input: string) {
  const text = input.normalize('NFKC').toLowerCase();
  const words = Array.from(new Intl.Segmenter('en', { granularity: 'word' }).segment(text))
    .filter(s => s.isWordLike).map(s => s.segment);
  const { keys } = intent(text, words);
  const before = [...keys];
  const preferred = readIntent(text, keys);
  assert.deepEqual([...keys], before);
  if (preferred) assert.ok(reads.has(preferred), 'unknown read ' + preferred);
  return preferred;
}

const subjects: Record<string, string[]> = {
  'calendar.personal.default': ['What color is my default calendar?', '¿Cuál es mi calendario predeterminado?', '既定の予定表を確認'],
  'calendar.personal.view': ['What is on my calendar on Friday?', '¿Qué reuniones tengo mañana?', '来週の予定を見せて'],
  'calendar.personal.namedInstances': ['Show exceptions for the recurring event on another calendar', 'Ver la serie en otro calendario', '別の予定表の定期イベントの例外を確認'],
  'calendar.personal.event': ['What was my response to this invitation?', '¿Está activo el recordatorio de esta cita?', 'この予定の通知を確認'],
  'calendar.shared.calendars': ['List calendars shared with me', 'Ver calendarios compartidos', '共有された予定表の一覧'],
  'calendar.availability.schedule': ['Find a free slot next week', '¿Cuándo estará libre la sala?', '明日の空き時間は？'],
  'calendar.work.recurrences': ['Which work days are remote?', '¿Qué días de trabajo son de teletrabajo?', '在宅勤務の勤務時間を確認'],
  'meetings.transcripts.content': ['Who said what in our meeting?', '¿Quién dijo eso en la reunión?', '会議での発言を文字起こしで読む'],
  'meetings.transcripts.list': ['Which transcripts exist for this meeting?', 'Ver transcripciones de la reunión', '会議の文字起こし一覧'],
  'meetings.recordings.get': ['When did this meeting recording start?', '¿Cuándo se hizo esta grabación?', 'この会議の録画はいつ？'],
  'meetings.attendance.records': ['Who joined the meeting late?', '¿Cuántos minutos estuvo cada participante en la reunión?', '会議の入退室時刻と参加者を確認'],
  'meetings.attendance.report': ['How many people attended the meeting?', '¿Cuántos asistieron a la reunión?', '会議の出席者数は何人？'],
  'people.reporting.directReports': ['Who reports directly to me?', '¿Quiénes están a mi cargo?', '直属の部下の名前を教えて'],
  'people.reporting.manager': ['Who is my supervisor?', '¿Quién es mi jefa?', '上司は誰ですか'],
  'people.directory.lookup': ['Find a colleague by work email', 'Buscar a una compañera por correo', 'メールで同僚を検索'],
  'people.contacts.folderPhoto': ['What are the photo dimensions of a contact in a folder?', 'Ver el tamaño de la foto del contacto en la carpeta', 'フォルダー内の連絡先の写真サイズ'],
  'people.profile.image': ['Show me my profile picture', 'Quiero ver mi foto de perfil', '自分のプロフィール写真を表示'],
  'people.profile.sizes': ['What profile photo sizes are available?', '¿Qué tamaños de foto de perfil hay disponibles?', 'プロフィール写真のサイズ一覧'],
  'teams.chatMessages': ['When was this Teams chat message sent?', 'Fechas de mensajes del chat de Teams', 'Teamsのチャットメッセージの送信日時'],
  'teams.chatMembers': ['Who is in this Teams chat?', 'Participantes de este chat de Teams', 'Teamsのチャットの参加者'],
  'teams.allChannelMembers': ['Show channel members including inherited members', 'Miembros directos e indirectos del canal', 'チャネルの間接メンバーも表示'],
  'teams.replies': ['List replies under a Teams post', 'Respuestas a la publicación de Teams', 'チャネルの投稿への返信を確認'],
  'teams.incomingChannels': ['Which channels are shared with our team?', 'Canales compartidos por otros equipos', '他チームから共有されたチャネルの一覧'],
  'tasks.todo.step': ['Is this To Do checklist step complete?', '¿Está marcado este paso de To Do?', 'To Do のこのステップは完了済みですか'],
  'tasks.todo.attachments': ['Show attachments for this To Do task', 'Ver adjuntos de esta tarea de To Do', 'To Do タスクの添付ファイル一覧'],
  'tasks.todo.references': ['List references linked to this To Do task', 'Ver referencias de esta tarea de To Do', 'To Do タスクの参照一覧'],
  'tasks.planner.history': ['Who edited this Planner task?', 'Historial de cambios de esta tarea de Planner', 'Planner タスクの変更履歴を確認'],
  'tasks.planner.myDay': ['What is on My Day in Planner?', 'Ver Mi día de Planner', 'Planner のマイデイを見せて'],
  'tasks.planner.assignments': ['How many assignees does this Planner task have?', '¿Estoy asignado a esta tarea de Planner?', 'Planner タスクの担当者数は？'],
  'tasks.planner.assignedDelta': ['Show changes since my last Planner assignment sync', 'Cambios en mis tareas asignadas de Planner', 'Planner の自分の担当タスクの前回からの差分'],
  'tasks.planner.bucketTasks': ['Tasks in this Planner bucket', 'Tareas en el depósito de Planner', 'Planner のバケット内のタスク'],
  'tasks.planner.comments': ['Read comments on the Planner task', 'Leer los comentarios de Planner', 'Plannerのコメントを確認'],
  'mail.messages.status': ['Is this message still a draft?', '¿Tiene adjuntos este mensaje?', 'このメールの配信停止は可能ですか'],
  'mail.settings.replies': ['Is my out of office reply enabled?', 'Ver estado de las respuestas automáticas del correo', 'メールの自動応答は有効ですか'],
  'mail.folders.operations': ['Show the progress of the mail folder operation', 'Progreso de las operaciones de la carpeta de correo', 'メールフォルダーの処理状況'],
  'mail.rules.get': ['Is this Inbox rule enabled?', '¿Tiene errores esta regla del buzón?', 'このメールルールは有効ですか'],
  'mail.notes.attachments': ['Find files attached to an Outlook note', 'Ver adjuntos de una nota de Outlook', 'Outlook メモの添付ファイル'],
  'mail.settings.locale': ['What is my mailbox time zone?', 'Formato de fecha del buzón', 'メールの日付形式を確認'],
  'files.drive.item.versions.list': ['Earlier versions of this OneDrive file', 'Versiones del archivo en OneDrive', 'OneDrive ファイルのバージョン履歴'],
  'files.textRange': ['Read the first bytes of a text file', 'Leer parte del archivo de texto', 'テキストファイルの一部を読む'],
  'files.document.pptx': ['Read the text on the slides', 'Leer el texto de las diapositivas', 'スライドのテキストを表示'],
  'onenote.sharedPages': ['Page titles in a shared OneNote section', 'Títulos de las páginas compartidas de OneNote', '共有 OneNote セクションのページ一覧'],
  'onenote.text': ['What does the OneNote page say? Show plain text', 'Ver el texto de la página de OneNote', 'OneNote のページ本文を確認'],
  'onenote.groupSections': ['Sections inside this OneNote group', 'Secciones del grupo de OneNote', 'OneNote グループ内のセクションを表示'],
  'sharepoint.columns.listType': ['List columns of a SharePoint list content type', 'Campos del tipo de contenido de la lista de SharePoint', 'SharePoint リストのコンテンツタイプの列一覧'],
  'sharepoint.pages.verticalSection': ['Side section on a SharePoint page', 'Sección vertical de la página de SharePoint', 'SharePoint ページの垂直セクション'],
  'sharepoint.pages.newsLinks': ['List SharePoint news links', 'Ver enlaces de noticias de SharePoint', 'SharePoint のニュースリンク一覧'],
  'sharepoint.taxonomy.languages': ['Languages in the SharePoint term store', 'Idiomas del almacén de términos de SharePoint', 'SharePoint 用語ストアの言語一覧'],
  'sharepoint.versions.sets': ['Show SharePoint document set snapshots', 'Versiones de conjuntos de documentos de SharePoint', 'SharePoint のドキュメントセットのバージョン一覧'],
};

test('read preferences preserve the object, owner and granularity in three languages', () => {
  const mismatches: string[] = [];
  for (const [op, examples] of Object.entries(subjects)) {
    for (const phrase of examples) {
      const result = preference(phrase);
      if (result !== op) mismatches.push(phrase + ' -> ' + result + ' expected ' + op);
    }
  }
  assert.deepEqual(mismatches, []);
});

test('ambiguous workloads and unsupported targets get no preferred read', () => {
  for (const phrase of ['Planner or To Do task history', 'OneNote or SharePoint page text', 'Teams chat or channel posts',
    'Events in my shared calendar', 'Which recordings and transcripts exist?', 'Play this Teams meeting recording',
    'Show me a photo of the sunset', 'List Excel worksheet names',
    'Read a word', 'My meeting with my boss tomorrow', 'Who reports to my boss?', 'Find message attachments in OneDrive',
    'Show saved workbook formulas', 'Teams presence history', 'How much free storage is available?', 'Shared free time',
    'Create a calendar event', 'Cancelar la reunión', 'カレンダーの予定を変更して', 'Anything new?', 'What time is it?', '¿Qué hay?', '何がありますか'])
    assert.equal(preference(phrase), undefined, phrase);
});

test('collection membership and available choices stay separate from container and current item details', () => {
  assert.equal(preference('What sections belong to this OneNote section group?'), 'onenote.groupSections');
  assert.equal(preference('¿Qué secciones hay en este grupo de OneNote?'), 'onenote.groupSections');
  assert.equal(preference('Which OneNote section groups are in this notebook?'), 'onenote.notebookGroups');
  assert.equal(preference("What's in this Planner bucket?"), 'tasks.planner.bucketTasks');
  assert.equal(preference("What's this Planner bucket called?"), 'tasks.planner.bucket');
  assert.equal(preference('¿Quién tiene acceso heredado al canal?'), 'teams.allChannelMembers');
  assert.equal(preference('¿Quién tiene acceso directo al canal?'), 'teams.channelMembers');
  assert.equal(preference('プロフィール写真で利用できるサイズは？'), 'people.profile.sizes');
  assert.equal(preference('プロフィール写真の現在のサイズは？'), 'people.profile.photo');
});
