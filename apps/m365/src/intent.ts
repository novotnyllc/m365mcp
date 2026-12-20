// Concepts are retrieval evidence only. Effects and access always come from
// the registered operation and the broker, never from translated text.
const sources = {
  mail: 'email emails inbox mailbox outlook correo correos buzón entrada メール 受信箱 受信トレイ',
  calendar: 'calendars agenda calendario calendarios カレンダー 予定表',
  excel: 'workbook spreadsheet libro hoja ブック 表計算',
  files: 'file onedrive archivo archivos fichero ficheros ファイル',
  todo: 'to_do to-do pendientes やること',
  planner: 'プランナー',
  teams: 'チームズ',
  meetings: 'meeting reunión reuniones 会議 ミーティング',
  sharepoint: 'シェアポイント',
  onenote: 'ワンノート',
};

const objects = {
  automatic: 'out_of_office automatic vacation absence automáticas ausencia vacaciones 不在 自動応答',
  joined: 'belong member_of part_of pertenezco participo 参加している',
  detail: 'details specific single individual detalle detalles concreta concreto 個別 詳細',
  container: 'inside within under contents in_this in_the in_a inside_of dentro contiene dentro_de en_esta en_la en_este en_el 中身 中の 内の フォルダの フォルダーの',
  duration: 'how_long length minutes duración cuanto_tiempo minutos 滞在 時間帯 入退室',
  download: 'download full whole entire complete descargar completo entero 全文 全体 ダウンロード',
  delta: 'incremental difference since desde diferencia 差分 増分 前回',
  favorites: 'favorite starred pinned favorito favoritos destacados お気に入り ピン留め',
  goal: 'goals objective objectives objetivo objetivos meta metas ゴール 目標',
  label: 'labels tags etiquetas etiqueta ラベル',
  primary: 'general main principal predeterminado メイン 一般',
  lookup: 'colleague coworker directory colleague co_worker directorio compañero compañera 同僚 社員 ディレクトリ',
  suggestions: 'suggested relevant frequent recommended frecuentes sugerencias sugeridos おすすめ 候補 関連',
  image: 'picture binary pixels imagen imagenes 画像 本体',
  sizes: 'size dimensions resolution tamaño tamaños dimensiones resolución 解像度 サイズ',
  name: 'names named_range nombres nombre 名前 定義名',
  message: 'said dijo やり取り messages mensaje mensajes メッセージ',
  draft: 'drafts borrador borradores 下書き 草稿',
  folder: 'folders carpeta carpetas フォルダ',
  child: 'children nested subfolders subfolder underneath below under subcarpeta subcarpetas debajo hijas anidadas サブフォルダ 子フォルダ 下位 の下',
  root: 'top_level raíz ルート 最上位',
  attachment: 'attachments attached adjunto adjunta adjuntos adjuntas anexos 添付',
  note: 'notes nota notas メモ',
  category: 'categories categoría categorías 分類 カテゴリ',
  rule: 'rules regla reglas ルール',
  hours: 'working work hora horas horario laboral 勤務時間 稼働時間 就業時間',
  unread: 'unopened not_read sin_leer no_leídos 未読 未開封 読んでいない',
  thread: 'conversation conversations correspondence hilo conversación スレッド やり取り 会話',
  appointment: 'appointments cita citas アポイント 予約',
  item: 'items entry row elemento elementos fila filas 項目 アイテム 行',
  event: 'events appointment appointments cita citas evento eventos 予定 イベント',
  view: 'today tomorrow week month upcoming yesterday agenda date dates mañana hoy ayer semana mes fecha fechas 今日 明日 昨日 来週 今週 来月 今月 日付',
  named: 'another other secondary named otro otra otros otras secundario 別の 他の セカンダリ',
  instances: 'series recurring repeat repeating serie repite recurrente periódica 繰り返し 定期',
  schedule: 'availability free busy free_busy available disponibilidad libre libres ocupado ocupados hueco 空き 空い 空く 都合 予定あり',
  shared: 'compartido compartida compartidos compartidas 共有',
  group: 'groups grupo grupos グループ',
  worksheet: 'worksheets sheet sheets tab tabs hoja hojas pestaña pestañas シート タブ',
  table: 'tables tabla tablas テーブル',
  drive: 'drives unidad unidades ドライブ',
  version: 'versions revisiones versiones バージョン 版履歴',
  docx: 'word ワード',
  pptx: 'powerpoint slides presentation diapositivas presentación スライド プレゼン',
  xlsx: 'workbook libro ブック',
  range: 'part portion byte bytes chunk fragmento parte tramo バイト 一部 範囲',
  content: 'text contents body read texto contenido cuerpo leer lee 本文 内容 読ん 読み テキスト',
  attendance: 'attend attendance asistió asistieron asistencia 出席 参加者',
  records: 'attendees attended joined minutes duration participants participante participantes asistió asistieron minutos duración 参加者 入退室 滞在 参加時間 出席者',
  report: 'reports count headcount total informe informes cantidad レポート 人数',
  transcript: 'transcripts transcription transcripción transcripciones 文字起こし 書き起こし トランスクリプト',
  recording: 'recordings recorded grabación grabaciones 録画 録音',
  link: 'links url enlace enlaces vínculo vínculos リンク',
  notebook: 'notebooks bloc blocs ノートブック',
  section: 'sections sección secciones セクション',
  page: 'pages página páginas ページ',
  manager: 'boss supervisor report_to reports_to lead jefe jefa superior responsable 上司 上長',
  direct: 'reports report_to_me subordinates subordinados equipo_a_cargo 部下 直属',
  contact: 'contacts contacto contactos 連絡先',
  photo: 'picture avatar foto fotos 写真 画像',
  profile: 'perfil プロフィール プロファイル',
  languages: 'language idioma idiomas lengua lenguas 言語',
  skills: 'skill habilidades competencias スキル',
  site: 'sites sitio sitios サイト',
  followed: 'follow following sigo siguiendo フォロー',
  template: 'templates plantilla plantillas テンプレート',
  column: 'columns columna columnas 列',
  list: 'lists lista listas リスト',
  task: 'tasks tarea tareas pendiente タスク 作業',
  step: 'steps checklist item_checklist paso pasos subtarea subtareas lista_de_comprobación ステップ チェックリスト 手順 サブタスク',
  plan: 'plans planes プラン 計画',
  bucket: 'buckets depósito depósitos cubo cubos バケット',
  assigned: 'assignment assignments asignado asignada asignados asignadas asignaron 割り当 担当',
  history: 'changes changed modified edits historial cambios cambió 更新履歴 変更履歴',
  comment: 'comments comentario comentarios コメント',
  team: 'teams equipo equipos チーム',
  member: 'members membership roster miembros miembro integrantes personas gente メンバー 所属',
  channel: 'channels canal canales チャネル チャンネル',
  chat: 'chats conversation conversación チャット',
  post: 'posts publication publications publicación publicaciones 投稿',
  reply: 'replies response responses respuesta respuestas contestaciones 返信 返答',
  all: 'inherited indirect heredado indirectos indirecto 経由 継承 間接',
  incoming: 'external other_teams externos entrantes 他チーム 外部',
  presence: 'online away status available busy estado conectado disponible ocupado ausente オンライン プレゼンス 退席 連絡可能',
};

const verbs = {
  create: 'add make put compose prepare write start crear agregar añadir hacer redactar preparar escribir 作成 作っ 作り 作る 新規 追加 書いて',
  delete: 'remove erase eliminate discard borrar quitar eliminar suprimir 削除 消して 消す 取り除',
  rename: 'retitle new_name renombrar nuevo_nombre 名前変更 改名',
  edit: 'modify revise update change shorten rewrite reword trim fix correct replace switch set edit editar modificar cambiar actualizar corregir corrige acortar revisar reescribir 編集 修正 変更 直し 直す 変え 書き直 短く 推敲',
  complete: 'finish done close completar terminar finalizar terminada terminado 完了 終了 終わら',
  check: 'uncheck tick untick mark marcar desmarcar チェックを チェックし チェックする',
  recolor: 'recolour recolorear',
  organize: 'flag classify categorize tag organize categorizar clasificar organizar marcar フラグを 分類する',
  move: 'relocate file_this file_that file_mail file_the_message mover archivar trasladar pasar 移動 移し 仕分け',
  recall: 'retract take_back unsend recuperar retirar anular 取り消 取消 撤回',
  unsubscribe: 'opt_out stop_receiving cancelar_suscripción dar_de_baja darse_de_baja baja 配信停止 登録解除 購読解除',
  send: 'deliver enviar mandar 送信 送っ 送る 送ろ',
  post: 'publish announce leave publicar dejar escribir 投稿し 投稿する 掲載 書き込',
  reply: 'respond answer respond_to responder contestar 返信し 返信する 返事し',
  quote: 'cite citar 引用',
  mention: 'tag mencionar etiquetar メンション',
  react: 'like reaction emoji reaccionar reacción リアクション いいね 反応',
  unreact: 'unlike',
  forward: 'relay reenviar transferir 転送',
  share: 'compartir 共有し',
};

function plain(value: string) {
  // Preserve Japanese voicing marks when folding Latin accents.
  return value.normalize('NFKC').toLowerCase().replace(/\p{Script=Latin}+/gu,
    part => part.normalize('NFD').replace(/\p{M}/gu, ''));
}

const dictionary = new Map<string, string[]>();
for (const [concept, aliases] of Object.entries({ ...sources, ...objects })) {
  for (const word of [concept, ...aliases.split(' ')]) {
    const key = plain(word);
    dictionary.set(key, [...dictionary.get(key) ?? [], concept]);
  }
}

function dimensions(text: string) {
  const keys = new Set<string>();
  const words = text.match(/[a-z0-9]+/g) ?? [];
  for (const word of words) for (const key of dictionary.get(word) ?? []) keys.add(key);
  const phrase = '_' + words.join('_') + '_';
  for (const [word, names] of dictionary) {
    if (word.includes('_') ? phrase.includes('_' + word + '_') : /[^a-z0-9]/.test(word) && text.includes(word)) {
      for (const key of names) keys.add(key);
    }
  }
  return keys;
}

const commands = Object.entries(verbs).map(([key, terms]) =>
  [key, plain(key + ' ' + terms).split(' ')] as const);

export function intent(text: string, tokens: string[]) {
  const normalized = plain(text);
  const keys = dimensions(normalized);
  if (/\bfile (?:this|that|mail|the message)\b/.test(normalized)) keys.delete('files');
  if (keys.has('link') && /\battached\b/.test(normalized) && !/\battachments?\b/.test(normalized)) keys.delete('attachment');
  if (keys.has('manager') && !keys.has('meetings')) keys.delete('report');
  if (keys.has('duration') || keys.has('meetings')) keys.delete('joined');
  if (keys.has('bucket') && /\bin\b|\ben\b|内/.test(normalized)) keys.add('container');
  // 予定表 denotes the whole calendar. Only a separate event reference
  // supplies an item target for a change.
  if (normalized.includes('予定表') && !/予定(?!表)|イベント/.test(normalized)) keys.delete('event');
  const words = tokens.map(plain);
  const phrase = '_' + words.join('_') + '_';
  const acts = new Set<string>();
  for (const [verb, aliases] of commands) {
    if (aliases.some(word => {
      if (word.includes('_')) return phrase.includes('_' + word + '_');
      if (/[^a-z]/.test(word)) return normalized.includes(word);
      if (words.includes(word)) return true;
      if (word.length < 5 || !/[aei]r$/.test(word)) return false;
      const imperative = word.replace(/[ei]r$/, 'e').replace(/ar$/, 'a');
      return words.some(token => token.replace(/(?:les?|me|nos|s)$/, '').replace('ue', 'o').replace('ie', 'e') === imperative);
    })) acts.add(verb);
  }
  if (acts.has('edit') && /\b(name|title|nombre|titulo)\b|名前|名称|名を|タイトル/u.test(normalized)) acts.add('rename');
  if (acts.has('edit') && keys.has('category') && /\b(?:colou?r|red|green|blue|yellow|rojo|verde|azul|amarillo)\b|色/u.test(normalized)) acts.add('recolor');
  if (keys.has('draft') && /\b(?:new|nuevo|nueva|fresh|unsent)\b/.test(normalized)) acts.add('create');
  if (keys.has('step') && acts.has('complete')) acts.add('check');
  if (keys.has('category') && (acts.has('edit') || acts.has('create')) && keys.has('message')) acts.add('organize');
  if (acts.has('react') && (acts.has('delete') || /\b(undo|deshacer|retirar)\b/.test(normalized) || acts.has('recall') || /解除|外し|外す/.test(text))) acts.add('unreact');

  if (keys.has('comment') && acts.has('create')) acts.add('post');
  if (keys.has('chat') || keys.has('channel')) {
    if (acts.has('send') || acts.has('create')) acts.add('post');
  }
  if (/^email\s.*\bto\b/.test(text)) acts.add('send');
  if (/^draft\s/.test(text)) acts.add('create');
  if (keys.has('reply') && acts.has('create')) acts.add('reply');
  // In noun phrases, post/reply/reaction describe an existing object.
  if (/\b(?:this|that|the|a|channel|chat|my|last|previous) post\b/.test(normalized) && !/\b(?:publish|announce|send|write)\b/.test(normalized)) acts.delete('post');
  if (/\b(?:this|that|the|a|channel|my|last|previous) reply\b/.test(normalized) && !acts.has('create')) acts.delete('reply');
  if (!acts.has('unreact') && /\b(?:my|the|a|this|that) reaction\b/.test(normalized) && !acts.has('create')) acts.delete('react');
  const readOnly = /^(?:[¿]?(?:what|when|where|which|who|whose|why|did|has|have|should|show|list|find|read|view|que|quien|cuales|cuando|cuanto|muestra|ver|busca|lee)\b|how\s+(?:many|did|long|has))|\b(?:never|do not|don't|without|sin|no)\b|(?:した(?!い)|された|している|ですか|見せ|確認|読みたい|しない|せず|しなく|履歴)/u.test(normalized);
  // A descriptive adjective or an object is insufficient evidence for a change.
  if (readOnly) acts.clear();
  // A request for a specific change should never fall back to a nearby read.
  // Some verbs also describe state or inspection (check, complete, like).
  const directed = ['delete', 'rename', 'create', 'edit', 'move', 'unreact', 'forward', 'send',
    'recolor', 'quote', 'mention', 'unsubscribe', 'recall', 'organize'].some(verb => acts.has(verb)) ||
    (acts.has('complete') && keys.has('task')) || (acts.has('check') && keys.has('step')) ||
    (acts.has('reply') && !acts.has('post')) || (acts.has('post') && (keys.has('chat') || keys.has('channel') || keys.has('comment')));
  return { keys, acts, readOnly, directed };
}

type Intent = ReturnType<typeof intent>;
const annotations: Record<string, string> = {
  'calendar.personal.view': 'event', 'calendar.personal.namedView': 'event',
  'calendar.personal.instances': 'event', 'calendar.personal.namedInstances': 'event',
  'tasks.todo.references': 'link task', 'tasks.todo.tasks': 'list container', 'tasks.planner.bucketTasks': 'container',
  'files.drive.item.children.list': 'folder container', 'files.drive.root.children.list': 'folder',
  'people.contacts.inFolder': 'container', 'teams.joined': 'member', 'meetings.online.find': 'link',
  'meetings.attendance.records': 'duration', 'teams.allChannelMembers': 'member', 'teams.chatMessages': 'chat message',
  'teams.replies': 'channel post', 'teams.posts': 'channel',
  'mail.folderMessages': 'folder message', 'mail.children': 'folder',
  'tasks.planner.assigned': 'task', 'tasks.planner.details': 'task', 'tasks.planner.comments': 'task',
  'tasks.planner.history': 'task', 'tasks.todo.checklist': 'task', 'tasks.todo.attachments': 'task',
  'files.document.docx': 'content', 'files.document.pptx': 'content', 'files.document.xlsx': 'content',
  'mail.settings.replies': 'automatic', 'mail.get': 'message content',
};
type Profile = { keys: Set<string>; verb: string; target: string; source: string; many: boolean };
const profiles = new Map<string, Profile>();
function profile(op: string) {
  const saved = profiles.get(op);
  if (saved) return saved;
  const path = op.replace(/\.perform$/, '').split('.');
  const last = path.at(-1)!.split(/(?=[A-Z])/).map(s => s.toLowerCase());
  const source = path[0] === 'tasks' ? path[1]! : path[0]!;
  const nouns = path.slice(1).join(' ').replace(/([A-Z])/g, ' $1').toLowerCase();
  const keys = dimensions(nouns + ' ' + (annotations[op] ?? ''));
  keys.add(source);
  // Generic API verbs carry no object meaning.
  if (last[0] === 'list' && path.length > 2 && path[1] !== 'lists' && source !== 'todo') keys.delete('list');
  if (last[0] === 'get') keys.add('detail');
  if (source === 'teams' && !keys.has('team')) keys.add('team');
  const value = { keys, source, verb: last[0]!, target: last.at(-1)!, many: last[0] === 'list' || last.at(-1)!.endsWith('s') };
  profiles.set(op, value);
  return value;
}

export function affinity(query: Intent, op: string) {
  const { keys, many, source } = profile(op);
  let score = 0;
  for (const key of query.keys) {
    if (keys.has(key)) score += key === source ? 5 : 6;
    else if (key in sources && key !== 'files' && key !== 'meetings') score -= 3;
  }
  if (!score) return 0;
  if (many && !query.keys.has('detail')) score += 1;
  if (source === 'teams' && query.keys.has('chat') && !query.keys.has('member') && keys.has('member')) score -= 3;
  if (source === 'teams' && query.keys.has('chat') && keys.has('message')) score += 2;
  for (const key of keys) {
    if (key !== source && !query.keys.has(key)) score -= 1.5;
  }
  return Math.max(0, score);
}

export function changeIntent(query: Intent, id: string) {
  const { source, verb, target, keys } = profile(id);
  const { keys: nouns, acts } = query;
  if (!acts.size) return false;
  const has = (key: string) => nouns.has(key);
  const command = verb === 'add' ? 'create' : verb;
  if (!(acts.has(command) || (target === 'reply' && acts.has('reply') && source === 'mail'))) return false;
  if (source === 'calendar') {
    return target === 'appointment' && (has('appointment') || has('event')) && !has('meetings');
  }
  if (source === 'sharepoint') {
    return has('sharepoint') && has('item') && !has('folder') && !has('files');
  }
  if (source === 'onenote') return has('onenote') && has('page');
  if (source === 'todo' || source === 'planner') {
    if (has('todo') && source !== 'todo' || has('planner') && source !== 'planner') return false;
    if (target === source || has('sharepoint') || has('onenote')) return false;
    if (target !== 'step' && has('step') || target !== 'comment' && has('comment')) return false;
    if (!has(target)) return false;
  }
  if (source === 'teams') {
    if (!has('chat') && !has('post') && !has('channel') && !has('reply')) return false;
    const object = has('reply') && verb !== 'reply' ? 'reply' : has('post') || has('channel') ?
      (['react', 'unreact', 'forward'].includes(verb) ? 'post' : 'channel') : 'chat';
    if (target !== object || !has('chat') && !has('channel') && !has('post')) return false;
    const primary = ['unreact', 'react', 'forward', 'quote', 'mention', 'reply', 'post'].find(act => acts.has(act));
    return verb === primary;
  }
  if (source === 'mail') {
    if (has('chat') || has('channel') || has('teams') || has('post') || has('sharepoint') || has('calendar') || has('planner') || has('todo') || has('step') || has('task')) return false;
    if (target === 'reply') return acts.has('reply');
    if (target === 'draft') return !acts.has('reply') && !acts.has('send') &&
      (has('draft') || command === 'create' && (has('mail') || has('message')) && !has('folder') && !has('category'));
    if (keys.has('folder')) return has('folder') && !has('contact') && !has('files') &&
      !has('sharepoint') && (verb !== 'create' || (target === 'child') === has('child'));
    if (keys.has('category')) return has('category') && !has('message');
    if (keys.has('note')) return has('note') && !has('onenote');
    if (command === 'organize') return has('message') || has('mail');
    if (command === 'recall' || command === 'unsubscribe') return has('mail') || has('message') || command === 'unsubscribe';
    if (command === 'move' && (has('files') || has('contact') || has('folder') && !has('message') && !has('mail'))) return false;
    if (command === 'send') return !acts.has('recall') && (has('mail') || has('message'));
  }
  return true;
}
