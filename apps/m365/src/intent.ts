import { withdrawn, maskValues, requestClause, disposition, inspection as describesAction } from './routing-policy.ts';
import { calendarIntent, shortResponse } from './calendar-intent.ts';
import { scopedChange, requiresDirective } from './scoped-change-intent.ts';

// Concepts are retrieval evidence only. Effects and access always come from
// the registered operation and the broker, never from translated text.
const sources = {
  mail: 'bandeja email emails inbox mailbox outlook correo correos buzón entrada メール 受信箱 受信トレイ',
  calendar: 'calendars agenda calendario calendarios カレンダー 予定表',
  excel: 'workbook spreadsheet libro hoja ブック 表計算',
  files: 'file onedrive archivo archivos fichero ficheros ファイル',
  todo: 'to_do to-do pendientes やること',
  planner: 'プランナー',
  teams: 'チームズ',
  meetings: '打ち合わせ 打合せ call llamada 通話 meeting reunión reuniones 会議 ミーティング',
  sharepoint: 'シェアポイント',
  onenote: 'ワンノート',
};

const objects = {
  automatic: 'out_of_office automatic vacation absence automáticas ausencia vacaciones 不在 自動応答',
  count: '未読数 個数 投稿数 返信数 アイテム数 項目数 メッセージ数 how_many number_of total totals counts quantity cuántos cuántas número cantidad 件数 総数 合計 何人 何件 人数',
  flag: 'marker bandera flags flagged follow_up seguimiento marca marcas フラグ フォローアップ',
  status: 'state enabled disabled pending estado activa activado habilitada 状態 有効 無効',
  subscription: 'mailing opt_out unsubscribe unsubscribing newsletter mailing_list boletín suscripción suscrito suscrita baja 配信停止 購読 登録解除 メルマガ ニュースレター',
  remote: 'work_location ubicacion_laboral lugar_de_trabajo 勤務場所 勤務地 remotely home office onsite workplace remote casa presencial teletrabajo oficina 在宅 出社 リモート',
  speech: 'spoken speaker speakers dialogue conversation_text who_said said_what discussion spoke orador oradores dijo hablaron palabras 発言 発話 喋 話した 誰が何 音声',
  locale: 'timezone time_zone language regional settings idioma región zona_horaria 言語 地域 タイムゾーン',
  distribution: 'distribution mailing_list listas_de_distribución distribución 配布リスト 配信リスト',
  colleague: 'colega coworker co_worker companero companera 同僚',
  webinar: 'webinars webinario webinarios seminario_web seminarios_web ウェビナー ウェビナ',
  townhall: 'townhalls town_hall town_halls asamblea asambleas reunion_general reuniones_generales タウンホール',
  joined: 'me_he_unido me_uni belong member_of part_of pertenezco participo 参加している',
  detail: 'metadata properties info information selected chosen specific details metadatos datos propiedades información seleccionado seleccionada 選択した プロパティ 情報 single individual detalle detalles concreta concreto 個別 詳細',
  container: 'inside within under contents in_this in_the in_a inside_of dentro contiene dentro_de en_esta en_la en_este en_el 中身 中の 内の フォルダの フォルダーの',
  duration: 'how_long length minutes duración cuanto_tiempo minutos 滞在 時間帯 入退室',
  download: 'download full whole entire complete descargar completo entero 全文 全体 ダウンロード',
  delta: 'incremental difference since desde diferencia 差分 増分 前回',
  favorites: 'anclados ancladas fijados fijadas favorite starred pinned favorito favoritos destacados お気に入り ピン留め',
  goal: 'goals objective objectives objetivo objetivos meta metas ゴール 目標',
  label: 'labels tags etiquetas etiqueta ラベル',
  room: 'rooms meeting_room meeting_rooms workspace workspaces espacio_de_trabajo espacios_de_trabajo sala salas salones 会議室 作業スペース',
  primary: 'default predeterminada 既定 デフォルト general main principal predeterminado メイン 一般',
  lookup: 'empresa compañía organización personal_de 組織のユーザー アドレス colleague coworker directory employee staff internal 社内 組織内 勤務先 co_worker directorio compañero compañera 同僚 社員 ディレクトリ',
  suggestions: 'suggested relevant frequent recommended frecuentes sugerencias sugeridos おすすめ 候補 関連',
  image: 'pictures binary pixels imagen imagenes 画像 本体',
  sizes: 'size dimensions resolution resolutions sizes tamaño tamaños dimensiones resolución 解像度 サイズ',
  name: 'names named_range nombres nombre 名前 定義名',
  message: 'said dijo やり取り messages mensaje mensajes メッセージ',
  draft: 'drafts unsent borradores borrador borradores 下書き 草稿',
  folder: 'folders carpeta carpetas フォルダ',
  child: 'nested_subgroup subgroups subgrupos 直下 サブグループ 入れ子 children nested subfolders subfolder underneath below under subcarpeta subcarpetas debajo hijas anidadas サブフォルダ 子フォルダ 下位 の下',
  root: '直下 at_the_top top_of nivel_superior nivel_raíz 最上層 top_level raíz ルート 最上位',
  attachment: 'filenames filename attachments attached adjunto adjunta adjuntos adjuntas anexos 添付',
  note: 'notes nota notas メモ',
  category: 'categories categoría categorías 分類 カテゴリ',
  reminder: 'alerts アラート reminders recordatorio recordatorios aviso avisos リマインダー 通知設定',
  rule: 'rules regla reglas ルール',
  hours: 'working work workday jornada trabajo hora horas horario laboral 勤務時間 稼働時間 就業時間',
  unread: 'unopened not_read sin_leer no_leídos 未読 未開封 読んでいない',
  thread: 'conversation conversations correspondence hilo conversación スレッド やり取り 会話',
  appointment: 'appointments cita citas アポイント 予約',
  item: 'items entry row rows elemento elementos fila filas 項目 アイテム 行',
  event: 'events booking invite invitation invitación reserva 会合 appointment appointments cita citas evento eventos 予定 イベント',
  view: 'weekend weekends fortnight fin_de_semana 週末 翌週 monday tuesday wednesday thursday friday saturday sunday lunes martes miércoles jueves viernes sábado domingo periodo timeframe 月曜 火曜 水曜 木曜 金曜 土曜 日曜 期間 今朝 日程 today tomorrow week month upcoming yesterday agenda date dates mañana hoy ayer semana mes fecha fechas 今日 明日 昨日 来週 今週 来月 今月 日付',
  named: 'another other secondary named otro otra otros otras secundario 別の 他の セカンダリ',
  instances: 'occurrences recurrence periodic recurrencia repeticiones 定例 定期開催 series recurring repeat repeating serie repite recurrente periódica 繰り返し 定期',
  schedule: 'slots free_time availability free busy free_busy available disponibilidad libre libres ocupado ocupados hueco 空き 空い 空く 都合 予定あり',
  shared: 'delegated delegado delegada delegados delegadas 代理アクセス compartieron compartio compartieron_conmigo comparten comparten_conmigo shared_with_me shared_by compartido compartida compartidos compartidas 共有',
  group: 'groups grupo grupos グループ',
  worksheet: 'worksheets sheet sheets tab tabs hoja hojas pestaña pestañas シート タブ',
  table: 'tables tabla tablas テーブル',
  drive: 'drives unidad unidades ドライブ',
  version: '旧版 以前の版 過去の版 versions revisiones versiones バージョン 版履歴',
  docx: 'word ワード',
  pptx: 'powerpoint slides presentation diapositivas presentación スライド プレゼン',
  xlsx: 'workbook libro ブック',
  range: 'part portion byte bytes chunk fragmento parte tramo バイト 一部 範囲',
  content: 'text contents body read texto contenido cuerpo leer lee 本文 内容 読ん 読み テキスト',
  attendance: 'attend attendance asistió asistieron asistencia 出席 参加者',
  records: 'attendees attended joined minutes duration participants participante participantes asistió asistieron minutos duración 参加者 入退室 滞在 参加時間 出席者',
  report: 'reports headcount informe informes レポート',
  transcript: 'transcripts transcription transcripción transcripciones 文字起こし 書き起こし トランスクリプト',
  recording: 'recordings recorded grabación grabaciones 録画 録音',
  link: 'links url enlace enlaces vínculo vínculos リンク',
  notebook: 'notebooks bloc blocs ノートブック',
  section: 'sections sección secciones セクション',
  page: 'pages página páginas ページ',
  manager: 'supervises supervisa rindo_cuentas reporto boss supervisor report_to reports_to lead jefe jefa superior responsable 上司 上長',
  direct: 'work_under_me works_under_me reporting_directly_to_me reportan_a_mí me_reportan dependen_de_mí 配下 直属の社員 direct_reports directly_to_me reporting_to_me report_to_me report_directly_to_me a_mi_cargo dependen_de_mí subordinates subordinados equipo_a_cargo 部下 直属',
  contact: 'contacts contacto contactos 連絡先',
  photo: 'picture pictures headshot portrait avatar foto fotos 写真 画像',
  profile: 'perfil プロフィール プロファイル',
  languages: 'language idioma idiomas lengua lenguas 言語',
  skills: 'skill expertise aptitud aptitudes habilidades competencias スキル',
  site: 'sites sitio sitios サイト',
  followed: 'follow following sigo siguiendo フォロー',
  template: 'templates plantilla plantillas テンプレート',
  column: 'columns columna columnas 列',
  list: 'lists lista listas リスト',
  task: 'job jobs card cards tarjeta tarjetas カード tasks tarea tareas pendiente タスク 作業',
  step: 'steps checklist item_checklist paso pasos subtarea subtareas lista_de_comprobación ステップ チェックリスト 手順 サブタスク',
  plan: 'plans planes プラン 計画',
  bucket: 'buckets depósito depósitos cubo cubos バケット',
  assigned: 'assignment assignments asignado asignada asignados asignadas asignaron 割り当 担当',
  history: 'modificó cambiaron modificaron changes changed modified edits historial cambios cambió 更新履歴 変更履歴',
  comment: 'comenta comentar comments comentario comentarios コメント',
  team: 'teams equipo equipos チーム',
  member: 'members membership roster miembros miembro integrantes personas gente メンバー 所属',
  channel: 'channels canal canales チャネル チャンネル',
  chat: 'chats conversation conversación チャット',
  post: 'posts publication publications publicación publicaciones 投稿',
  reaction: 'reactions emoji emojis reacción reacciones リアクション 絵文字',
  reply: 'responded answered respondido contestado respondieron contestaron 回答済 返信済 返す文 返答案 返信案 answers answering replying responding replying_to respuesta contestación 返事 replies response responses respuesta respuestas contestaciones 返信 返答',
  all: 'through_another_team via_another_team a_través_de otro_equipo inherited indirect heredado indirectos indirecto 経由 継承 間接',
  incoming: 'external other_teams externos entrantes 他チーム 外部',
  presence: 'online away status available busy estado conectado disponible ocupado ausente オンライン プレゼンス 退席 連絡可能',
};

const verbs = {
  create: '新設 足して 足したい 加えて 加えたい get_ready leave_ready deja_listo deja_lista dejame_listo dejame_lista alistar preparar 用意 準備 保存して add haz hazme haznos make put put_together draw_up jot insert insertar 挿入し save set_up turn_into crear guardar apuntar incorporar つくっ 草案を 下書きに compose prepare write start agregar añadir hacer redactar preparar escribir 作成 作っ 作り 作る 追加 書いて',
  delete: 'remove get_rid_of clear_out trash drop quitar descartar desaparecer 削除し 取り消す erase eliminate discard borrar eliminar suprimir 削除 消して 消す 取り除',
  rename: 'retitle relabel new_name new_title different_name different_title otro_nombre otro_título nuevo_título denominar 改め リネーム renombrar nuevo_nombre 名前変更 改名',
  edit: '置換 置き換 訂正 substitute sustituir sustituye reemplazar 差し替 modify improve shorter longer polish revise proofread adjust amend tweak expand refine corregir mejorar ajustar cambiar arreglar 推敲 加筆 書き換 直し 手直し 整え update change shorten rewrite reword trim fix correct replace switch set edit editar modificar actualizar corrige acortar revisar reescribir 編集 修正 変更 直す 変え 書き直 短く',
  complete: 'tick_off check_off finish wrap_up cross_off mark_off finalizar acabar 済みに 終え close completar terminar 完了し 完了させ 終了し 終わら',
  check: 'uncheck cross_off tachar チェック外 tick untick mark marcar desmarcar チェックを チェックし チェックする',
  recolor: 'recolour recolorear',
  organize: 'unflag categorize flag classify categorize tag organize categorizar clasificar organizar marcar フラグを 分類する',
  move: 'refile llevar relocate transfer file_selected file_the_selected archive 移す 移さ 移動さ file_this file_that file_mail file_the_message mover archivar trasladar pasar 移動 移し 仕分け',
  recall: 'deshacer_el_envío undo_sending withdrawal retirada retract recall undo_send pull_back withdraw recuperar 撤回 取り戻 take_back unsend retirar anular 取り消 取消',
  unsubscribe: '配信解除 購読中止 get_me_off take_me_off opt_out unsubscribe stop_receiving darme_de_baja anular_suscripción desuscribir 購読をやめ 配信を止 配信を停止 購読を解除 cancelar_suscripción dar_de_baja darse_de_baja baja 配信停止 登録解除 購読解除',
  send: 'deliver enviar mandar 送信 送っ 送る 送ろ',
  post: 'comentar publish drop_a_message post_a_message put_up share_a_message コメントを残 書い 送信し 投稿を作 announce leave publicar dejar escribir 投稿し 投稿する 掲載 書き込',
  reply: 'respond write_back get_back contestación 返信案 返信を 返事を 返答し answer respond_to responder contestar 返信し 返信する 返事し',
  quote: 'cite citar 引用',
  mention: 'tag tagging mentioning mencionando notify @mencionar mencionar etiquetar メンション',
  react: 'like heart thumbs_up ハート thumbs_up me_gusta me_encanta いいね reaction emoji reaccionar reacción リアクション 反応',
  unreact: 'unlike',
  forward: 'relay reenviar transferir 転送',
  disable: 'turn_off switch_off deactivate desactivar deshabilitar inhabilitar apagar 無効に 無効化 オフに 停止し',
  hide: 'conceal hide_from ocultar esconder 非表示に 隠して 隠す',
  unhide: 'restore_visibility bring_back volver_a_mostrar vuelve_a_mostrar mostrar_de_nuevo restaurar 再表示 もう一度表示 表示に戻',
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

// A negative clause may concern a different effect from the request. In
// particular, retaining an unsent message is a valid drafting instruction.
function withoutDelivery(text: string) {
  return text
    .replace(/\b(?:without|do not|don't|dont|never|not|no|sin)\s+(?:actually |ever |lo |la |se )?(?:send(?:ing)?|envi(?:ar|es|e)|mand(?:ar|es|e))(?:lo|la|los|las)?\b/g, ' ')
    .replace(/(?:送信|送)(?:は|を)?(?:しないで?|せずに?|らずに?|らないで?|しなくて|しません|る前に)/g, ' ');
}

// A recipient group is not a request to act on multiple messages. Keep
// the object, polarity and unsupported-address checks on the full request.
const replyAll = /\b(?:reply(?:ing)?|respond(?:ing)?|response|answer)[ -](?:to )?(?:all|everyone|everybody)\b|\b(?:respuesta|responder?|contestar?|contestacion) a tod[oa]s\b|全員(?:に|へ|への)?返信|(?:メール|メッセージ)の全員宛(?:て)?に(?=[^。!?]{0,48}返信)|返信先全員/u;

function quotedDraft(text: string, keys: ReadonlySet<string>, acts: ReadonlySet<string>, noDelivery: boolean) {
  if (keys.has('chat') || keys.has('channel') || keys.has('teams')) return;
  const everyone = replyAll.test(text);
  const forward = /\b(?:forward|forwarding|reenvio|reenviar?(?:lo|la)?)\b|転送/u.test(text);
  if (!everyone && !forward) return;
  // Reply-all is bound to participants in one message. An arbitrary
  // audience or distribution list is a different request.
  if (/\b(?:employees?|staff|company|organization|mailing list|distribution list|emplead[oa]s?|personal de|empresa|organizacion|lista de distribucion)\b|全社員|全社|社内全員|配布リスト/u.test(text))
    return 'unsupported';
  if (everyone && forward || forward && keys.has('reply') ||
      !keys.has('draft') && !noDelivery || !acts.has('create') ||
      ['send', 'edit', 'delete', 'move', 'share'].some(action => acts.has(action)) ||
      /\b(?:bcc|cco|blind copy|copia oculta|automatic|automatica|rules?|reglas?)\b|自動|ルール|添付/u.test(text) ||
      forward && /\b(?:cc|copy to|con copia)\b/u.test(text)) return 'unsupported';
  return everyone ? 'mail.createReplyAll' : 'mail.createForward';
}

// Home changes are specific to the drive root and a single file format.
// Replacing a file and replacing text inside it are different operations.
function homeDocument(text: string, keys: ReadonlySet<string>, acts: ReadonlySet<string>) {
  if (!keys.has('root') || !/\b(?:onedrive|drive|unidad)\b|ドライブ/u.test(text) ||
      Object.keys(sources).some(source => source !== 'files' && keys.has(source)) ||
      /\b(?:shared|personal|subfolders?|nested|multiple|all|compartid[ao]|subcarpetas?|todos?|todas?)\b|共有|個人用|サブフォルダ|一括/u.test(text)) return;
  const targets = [
    /\b(?:txt|text file|plain text|(?:archivo|fichero) (?:nuevo )?de texto)\b|テキストファイル/u.test(text) && 'text',
    /\b(?:docx|microsoft word|word (?:document|file)|documento (?:de )?word)\b|ワード|word\s*文書/u.test(text) && 'docx',
    keys.has('pptx') && 'pptx',
  ].filter(Boolean);
  if (targets.length !== 1 || ['move', 'delete', 'rename', 'send', 'share'].some(action => acts.has(action))) return;
  // Changing two literal operands inside a document is a text replacement.
  const operandsOnly = /\b(?:change|cambiar?) value (?:to|por) value\b/.test(text);
  const replace = operandsOnly || /\b(?:replace|substitute|reemplazar?|sustituir|sustituye)\b|置換|置き換|書き換|差し替/u.test(text);
  if (replace === acts.has('create')) return;
  if (!replace && (!/\b(?:create|make|write|new|crear?|preparar?|nuev[oa]|escrib(?:e|ir))\b|作成|作っ|新規|新しい|保存して/u.test(text) ||
      /\b(?:shortcut|link|copy|attachment|acceso directo|enlace|copia|adjunto)\b|ショートカット|共有リンク|コピー|添付/u.test(text))) return;
  const content = text.replace(/\b(?:text file|(?:archivo|fichero) (?:nuevo )?de texto)\b/g, 'file');
  const operands = operandsOnly || /\b(?:replace|substitute) .+ (?:with|for|by) .+|\b(?:sustituye|sustituir|reemplazar?) .+ por .+|[^。]+を[^。]+に(?:置換|置き換|書き換|差し替)/u.test(content);
  if (replace && /\b(?:replace|substitute|reemplazar?|sustituye)\b[^.?!]*\b(?:file|document|presentation|slides?|archivo|documento|presentacion) (?:with|por|by)\b|(?:ファイル|文書|スライド)を.{1,30}に(?:置換|置き換)/u.test(text)) return;
  if (replace && !operands && !/\b(?:text|phrase|sentence|string|word (?:in|with)|texto|frase|palabra|cadena)\b|語句|文字列|文言|テキスト(?!ファイル)/u.test(content)) return;
  return 'files.' + targets[0] + (replace ? '.replaceInRoot' : '.createInRoot');
}

// Distinguish a request for a blank sheet from a change inside a sheet.
// The registered contract still validates the address, content and owner.
function workbookChange(text: string, keys: ReadonlySet<string>, acts: ReadonlySet<string>) {
  if (!keys.has('excel') || !/\b(?:excel|workbook|spreadsheet|libro de calculo)\b|ブック|表計算/u.test(text)) return;
  if (['shared', 'sharepoint', 'mail', 'chat', 'teams', 'planner', 'todo', 'channel', 'table', 'column', 'onenote'].some(k => keys.has(k)) ||
      ['send', 'delete', 'edit', 'move', 'rename', 'mention', 'reply'].some(a => acts.has(a)) ||
      /@|\b(?:personal|private|multiple|all|each|every|varios|varias|todas|todos|copy|duplicate|copia|duplica)\b|個人用|複数|全て|一括|複製|コピー/u.test(text)) return;
  if (/\b(?:charts?|buttons?|formulas?|rows?|graficos?|boton(?:es)?|filas?)\b|グラフ|ボタン|数式|行/u.test(text)) return;
  const addresses = text.match(/\b[a-z]{1,3}[1-9]\d{0,6}\b/g) ?? [];
  const cell = addresses.length === 1 || /\b(?:cell|celda)\b|セル/u.test(text);
  if (keys.has('comment')) {
    if (!cell || addresses.length > 1 || /\b(?:range|rango|cells|celdas|comments|comentarios)\b|範囲/.test(text)) return;
    return acts.has('post') ? 'excel.comments.create' : undefined;
  }
  if (!keys.has('worksheet') || !acts.has('create') || cell) return;
  if (/\b(?:new workbook|nuevo libro|libro nuevo|with data|con datos)\b|新(?:規|しい)ブック|データ入り/u.test(text)) return;
  // An existing sheet can be a destination for an unrelated edit.
  const target = /\b(?:add|insert|make|create|give me a new) (?:(?:a|one|another|new|blank|empty|excel) ){0,4}(?:sheet|worksheet|tab)\b|\b(?:agrega|anade|crea|inserta)r? (?:a (?:este |el |mi )?libro(?: de excel)? )?(?:(?:una|nueva|otra) ){0,2}(?:hoja|pestana)\b|シート(?:を|の追加|追加|作成)/u;
  if (target.test(text)) return 'excel.worksheets.add';
}

export function intent(text: string, tokens: string[]) {
  const original = plain(text).replaceAll('’', "'");
  // Quoted reaction labels are bounded values, not free-form commands.
  // Preserve them only as arguments of an explicit reaction directive.
  const reaction = original.replace(/^(pon|agrega|anade|put|add) ((?:un|a) )?["“«](like|me gusta)["”»](?= (?:on|en) )/u, '$1 $2$3')
    .replace(/「いいね」(?=を(?:付け|つけ)て)/gu, 'いいね');
  const request = maskValues(reaction).replace(/^(?:(?:please|could you|would you|can you|would like to|i would like to|i'd like to|i want to|i need to|por favor|quiero|me gustaria|necesito|podrias|puedes)[, ]+)+/u, '');
  const delivery = withoutDelivery(request);
  const noDelivery = delivery !== request;
  // A Japanese title, quoted message, or purpose can contain a second
  // verb. Scope inspection words to the request, excluding those values.
  // Mask a named file before parsing punctuation. In Spanish "llamada"
  // can otherwise be interpreted as a call rather than a naming clause.
  const normalized = requestClause(delivery.replace(/\b(?:called|named|titled|llamad[oa]|titulad[oa]) [\w.-]+\.(txt|docx|pptx|xlsx)\b/gu, 'file.$1'))
    // A result name or message body can itself contain imperative words.
    .replace(/\b((?:change|rename|retitle) (?:it|this|that|the (?:name|title)) to) [^.?!]+?(?= and |[.?!]|$)/u, '$1 value')
    .replace(/かどうか(?=(?:尋ね|聞|問い合わせ))/gu, '内容を')
    .replace(/確認(?=のメールを(?:送|送信)|してほしいと(?:メッセージ|メール)を送)/gu, '内容')
    .replace(/(?:ある|いる|ない)か(?:尋ね|聞|問い合わせ)(?:る|く|て|た)/gu, '内容の')
    // A basename can itself be a verb, including in unsegmented text.
    .replace(/\b[a-z0-9_-]+\.(txt|docx|pptx|xlsx)\b/gu, 'file.$1')
    // Japanese reported speech ending in と supplies message content.
    // The governing action follows the quotation.
    .replace(/(?:確認|検討|調査|閲覧|承認)(?:した|済み|しました)と(?=[^。?!]{0,32}(?:メール|伝え|連絡|通知|送信))/gu, '文と')
    .replace(/((?:名前|名称|タイトル|名)を)(?!一覧)[^。?!]{1,64}?(に(?:変え|変更|し))/gu, '$1値$2')
    .replace(/(?:確認|検討|閲覧|見直し|チェック)(?:用|のため)(?=に|の)/gu, '')
    .replace(/(?:確認|見せ|知りたい|読みたい|履歴)(?=[^。?!]{0,24}と(?:コメント|返信|返事|投稿|書き込))/gu, '文');
  const keys = dimensions(normalized);
  // Preserve calendar ownership before masking its title. An explicit
  // name is not consent to target the default calendar.
  if (keys.has('calendar') && (/\b(?:calendar (?:named|called)|calendario (?:llamado|que se llama|con el nombre))\b|(?:value\s*(?:という|の)?|用の)(?:カレンダー|予定表)|\b(?:value calendar|calendario value)\b/u.test(request) ||
      /\b(?:in|on|from|to) (?:my|the) (?!Main |Default |Primary |Regular |Usual |Outlook |Microsoft |Teams |Shared )[\p{Lu}][\p{L}\d-]*(?: [\p{Lu}][\p{L}\d-]*){0,2} calendar\b|\b(?:del|al|en el) calendario (?!Principal\b|Predeterminado\b)[\p{Lu}][\p{L}\d-]*\b/u.test(maskValues(text))))
    keys.add('named');
  if (keys.has('files') && /(?:onedrive|ドライブ)の一番上/u.test(normalized)) keys.add('root');
  // 共有する is an instruction to share, not a delegated owner.
  if (keys.has('shared') && /共有し(?:て|たい)(?:ください)?$/.test(normalized) && !dimensions(normalized.replace(/共有し/gu, '')).has('shared'))
    keys.delete('shared');
  // The temporal clause may be the only mention of a workload.
  // Preserve its owner when the main request uses a pronoun.
  if (/\b(?:before|prior to|antes de)\b|前に/u.test(request) && !Object.keys(sources).some(k => keys.has(k))) {
    const context = dimensions(request);
    for (const key of Object.keys(sources)) if (context.has(key)) keys.add(key);
  }
  // Japanese compounds may include an unrelated shorter noun. Resolve
  // nested names before comparing workload, operation and object.
  if (keys.has('notebook') && !/excel|xlsx|ワークブック/i.test(normalized)) {
    keys.delete('excel');
    keys.delete('xlsx');
  }
  if (keys.has('attachment') && !/onedrive|drive|ドライブ|sharepoint/.test(normalized)) keys.delete('files');
  const filing = /\bfile (?:this|that|mail|the|selected)\b/.test(normalized);
  if (filing || /\bcarpeta (?:de )?archivo\b/.test(normalized)) keys.delete('files');
  if (/\b(?:deja|dejame|tener) lista\b/.test(normalized)) keys.delete('list');
  // Spanish quantifier vs the product name, and descriptive rule
  // predicates vs references to actual files.
  if (/\btodo (?:mi|el|su|este|lo|un|onedrive|outlook|sharepoint|teams)\b/.test(normalized) && !/\bto do\b/.test(normalized)) keys.delete('todo');
  if (keys.has('sharepoint') && keys.has('list') && /\bentradas?\b/.test(normalized)) {
    keys.add('item');
    if (!/\bbandeja\b/.test(normalized)) keys.delete('mail');
  }
  if (keys.has('rule') && (keys.has('onenote') || keys.has('notebook')) && !keys.has('mail')) keys.delete('rule');
  if (keys.has('rule') && /\b(?:that|which) files\b/.test(normalized)) keys.delete('files');
  if (keys.has('todo') && keys.has('item') && !keys.has('step')) keys.add('task');
  if (keys.has('link') && /\battached\b/.test(normalized) && !/\battachments?\b/.test(normalized)) keys.delete('attachment');
  if (keys.has('teams') && keys.has('thread') && !keys.has('chat')) keys.add('channel');
  if (keys.has('folder') && /\b(?:inside|under|within|beneath|below|dentro de|debajo de|en) (?:the |my |this |a |la |mi |esta )?(?:inbox|folder|carpeta|bandeja de entrada)\b|(?:受信トレイ|フォルダー?)(?:内|の中|の下|配下)/.test(normalized))
    keys.add('nested');
  if (keys.has('folder') && /\b(?:folders?|carpetas?)\b.*\b(?:under|inside|within|below|dentro|cuelgan)\b.*\b(?:folders?|carpetas?)\b|フォルダー?.*(?:の中|の下|配下).*フォルダ/u.test(normalized))
    keys.add('child');
  if (keys.has('child') && /subfolder|subcarpeta|サブフォルダ/.test(normalized)) keys.add('folder');
  // The direction of a reporting relationship matters more than the word
  // 'report'. A manager's own reports are not the signed-in user's team.
  if (keys.has('colleague') && /\breports? (?:directly )?to\b/.test(normalized)) keys.add('direct');
  if (/\b(?:dependen|reportan|responden) (?:directamente )?(?:de|a) mi\b/.test(normalized)) keys.add('direct');
  if (/\b(?:people|persons?|contacts?|personas?|contactos?|colleagues|companeros)\b/.test(normalized) &&
      /\b(?:suggests?|recommends?|sugiere[n]?|recomienda[n]?)\b/.test(normalized)) keys.add('suggestions');
  if (keys.has('root') && (keys.has('files') || keys.has('drive'))) {
    keys.delete('manager');
    // Exact name lookup is a distinct option from broad search and
    // listing. A file extension in a content request is not a lookup.
    const byName = /\b(?:exact (?:file ?)?name|nombre exacto)\b|完全一致/.test(normalized);
    const locate = /\b(?:locate|find|lookup|look up|buscar?|localiza|encuentra)\b|検索|探し|見つけ/.test(normalized);
    const filename = /\.(?:docx|pptx|xlsx|txt)\b/u.test(request);
    if ((byName || locate && filename) && !keys.has('shared') && !keys.has('sharepoint') &&
        !/\b(?:containing|contents?|contains?|including|within|subfolders?|contenido|contiene|subcarpetas?)\b|サブフォルダ|内容|本文/.test(normalized))
      keys.add('exactRoot');
  }
  if (keys.has('manager') && !/\b(subordinates?|direct reports?)\b|部下/.test(normalized)) keys.delete('direct');
  if (keys.has('files') && !keys.has('meetings')) keys.delete('report');
  if (keys.has('manager') && !keys.has('meetings')) keys.delete('report');
  if (keys.has('duration') || keys.has('meetings')) keys.delete('joined');
  else if (keys.has('team') && keys.has('joined')) keys.delete('records');
  if (keys.has('calendar') && /\b(?:shares|comparten?)\b/.test(normalized)) keys.add('shared');
  if (keys.has('bucket') && /\bin\b|\ben\b|内/.test(normalized)) keys.add('container');
  // 予定表 denotes the whole calendar. Only a separate event reference
  // supplies an item target for a change.
  if (normalized.includes('予定表') && !/予定(?!表)|イベント/.test(normalized)) keys.delete('event');
  if (keys.has('chat') && /\b(who|quien|quienes)\b|誰/.test(normalized) && !keys.has('message')) keys.add('member');
  if (keys.has('photo') && !keys.has('sizes')) keys.add('image');
  if (keys.has('photo') && !keys.has('contact')) keys.add('profile');
  if (keys.has('subscription') && !keys.has('automatic')) keys.add('status');
  // A unit of time alone is not an attendance record.
  if (keys.has('duration') && !keys.has('meetings') && !keys.has('attendance') && !keys.has('report') &&
      /\b(?:minutes|minutos)\b/.test(normalized) && !/\b(?:joined|attended|participants?|participantes?)\b/.test(normalized)) {
    keys.delete('records');
    keys.delete('duration');
  }
  if ((keys.has('report') || keys.has('records') || keys.has('meetings') && keys.has('count') && !keys.has('room')) && !keys.has('direct')) keys.add('attendance');
  // A recording's duration is not a participant's attendance time.
  if (keys.has('recording') || keys.has('transcript')) keys.delete('attendance');
  if (keys.has('attendance') && keys.has('count') && !keys.has('duration')) keys.add('detail');
  if (keys.has('speech') && keys.has('meetings')) keys.add('transcript');
  if (keys.has('folder') && keys.has('count')) keys.add('detail');
  if (keys.has('calendar') && /\b(?:second|additional|alternate|non-default) calendar|segundo calendario|calendario (?:alternativo|adicional|secundario)|サブ(?:カレンダー|予定表)|既定以外/.test(normalized)) keys.add('named');
  if (keys.has('event') && /\b(location|where|reminder|this|that|esta|este|donde|lugar|recordatorio)\b|場所|通知|この予定/.test(normalized)) keys.add('detail');
  if (keys.has('view') && (/\b(schedule|agenda|calendar|calendario)\b|予定/.test(normalized) || !keys.has('note') && /\boutlook\b/.test(normalized))) keys.add('calendar');
  if (keys.has('direct')) keys.delete('member');
  if (keys.has('instances')) keys.delete('detail');
  if (keys.has('view') && keys.has('calendar') && !/\b(free|busy|availability|disponibilidad)\b|空き/.test(normalized)) keys.delete('schedule');
  // Resolve product brands used as containers before scoring objects.
  if (keys.has('transcript') || keys.has('recording') || keys.has('attendance') && !keys.has('chat')) {
    keys.add('meetings');
    keys.delete('teams');
    keys.delete('team');
  }
  // Infer only the class of identifier. Never store a literal address
  // or copy one into an example or a follow-up action.
  if (/\b(?:work|business|company|corporate|office) (?:e-?mail|address)|(?:correo|direccion) (?:laboral|corporativ[oa])|勤務先.*メール/.test(normalized) &&
      /@|\b(?:who|whose|quien|quienes)\b|誰/.test(normalized)) keys.add('lookup');
  if (keys.has('teams') && (keys.has('status') || /\bavailability\b/.test(normalized)) && !keys.has('chat') && !keys.has('channel')) keys.add('presence');
  if (keys.has('calendar') || keys.has('contact') || keys.has('lookup') && !keys.has('shared')) keys.delete('mail');
  if (keys.has('mail') && keys.has('shared')) keys.add('delegatedInbox');
  // Ignore politeness markers as action words (notably “would like to”).
  // The infinitive describing the work in a task is not an instruction
  // to perform that work when updating a checklist.
  let commandText = keys.has('step') ? normalized.replace(/\b(?:tarea|paso) de [a-z]+[aei]r\b/g, '') : normalized;
  // Subject nouns in a composition request do not edit a saved draft.
  // Keep separate clauses and explicit revisions available to the policy.
  if (keys.has('draft')) {
    commandText = commandText
      .replace(/\b((?:about|regarding|on|sobre|acerca de) (?:(?!(?:and|then|y|luego)\b)[a-z]+ ){0,4})(?:change|update|cambio|actualizacion)\b/gu, '$1topic')
      .replace(/(?:変更|修正|更新)(?=の|について|に関する|案内|通知)/gu, '');
  }
  // Metadata compounds describe the message. Keep any separate delivery verb.
  commandText = commandText.replace(/送信(?=(?:した|された)?(?:日|時刻|時間|者|済み?|元|先|履歴|状況|状態))/gu, '');
  // Do not interpret predicative adjectives or relative clauses as verbs.
  // Keep the resource and state in normalized for read ranking.
  commandText = commandText
    .replace(/\bcomplete(?=\s+(?:in|for|on|by|as|with|at)\b|[.!?]|$)/gu, '')
    .replace(/(?:完了|終了)し(?:た|ている|ています)/gu, '');
  const words = commandText === original ? tokens.map(plain) : commandText.match(/[a-z0-9]+/g) ?? [];
  const phrase = '_' + words.join('_') + '_';
  const acts = new Set<string>();
  for (const [verb, aliases] of commands) {
    if (aliases.some(word => {
      if (word.includes('_')) return phrase.includes('_' + word + '_');
      if (/[^a-z]/.test(word)) return commandText.includes(word);
      if (words.includes(word)) return true;
      if (word.length < 5 || !/[aei]r$/.test(word)) return false;
      const imperative = word.replace(/[ei]r$/, 'e').replace(/ar$/, 'a');
      return words.some(token => {
        // Spanish imperatives may carry both indirect and direct object pronouns.
        const stem = token.replace(/(?:(?:se|me|nos)?l[oa]s?|les?|me|nos|s)$/, '');
        return token === imperative || stem === imperative || stem.replace('ue', 'o').replace('ie', 'e') === imperative;
      });
    })) acts.add(verb);
  }
  // An affirmative imperative governs its object. Limit the apparent
  // state question "incluye" to the interrogative or descriptive form.
  const insertStep = keys.has('step') && /^incluye (?:un|otro) (?:nuevo )?paso\b/u.test(normalized) &&
    !/[?¿]/.test(normalized);
  if (insertStep || keys.has('notebook') && /^abre (?:un |otro )?nuevo\b/u.test(normalized)) acts.add('create');
  // In Japanese the object of a request may contain a verb stem.
  // A sorting rule is not itself a command to move a message.
  if (keys.has('rule') && /仕分け(?:の)?ルール/.test(normalized) && !/移動|移し|仕分けし/.test(normalized))
    acts.delete('move');
  if (noDelivery) acts.delete('send');
  if (keys.has('chat') && acts.has('quote') && !keys.has('channel')) keys.delete('reply');
  if ((keys.has('message') || keys.has('mail')) && /\b(?:get|have|leave|make)\b.*\bready\b/.test(normalized))
    acts.add('create');
  if (keys.has('rule') && /\b(turn|switch)\b.*\boff\b/.test(normalized)) acts.add('disable');
  if (keys.has('folder') && /\b(?:open|abre|abrir)\b.*\b(new|nuev[ao])\b|新しいフォルダー?を/u.test(normalized)) acts.add('create');
  if (keys.has('folder') && keys.has('nested') && acts.has('create')) keys.add('child');
  // A past state in a relative clause cannot be the requested end state.
  // Resolve restoration only with evidence of visibility or prior hiding.
  if (keys.has('chat') && /非表示に(?:した(?!い)|していた|なった)|隠した(?!い)/u.test(normalized)) {
    acts.delete('hide');
    if (/(?:(?:元|表示|一覧)に戻(?:して|したい|す)|復元して)(?:ください)?$/u.test(normalized)) acts.add('unhide');
  }
  if (keys.has('chat') && /\b(?:bring|put|make)\b.*\b(?:back|visible)\b|\brestore (?:the |my |this )?hidden\b/.test(normalized))
    acts.add('unhide');
  if (!keys.has('flag') && !keys.has('category') && (keys.has('folder') || keys.has('message') && /\b(?:under|into|in|en|dentro)\b/.test(normalized)) && (keys.has('mail') || keys.has('message')) && /\b(put|place|drop|mueve|coloca|pon)\b|入れて|入れたい/.test(normalized)) {
    acts.add('move');
    acts.delete('create');
  }
  // Adding text to an existing draft edits the draft. Saving a message
  // as a draft describes a new unsent object.
  // Tone and length modifiers apply to an existing draft.
  if (keys.has('draft') && /\b(?:more|less|mas|menos)\s+(?:formal|concise|polite|friendly|direct|breve|corto|amable|directo|conciso)\b|(?:簡潔|丁寧|自然|短め)に(?:し|直)/u.test(normalized))
    acts.add('edit');
  if (keys.has('draft') && /\b(?:existing|current|already|started|previous|anterior|existente|ya (?:guardado|creado|empezado)|actual|agrega|anade|append|add|insert|remove)\b|作成済|既存|書きかけ|追記|書き足|一文|加筆/u.test(normalized) &&
      (acts.has('create') || /追加|書き足|追記/.test(normalized))) acts.add('edit');
  // 登録 can be a noun or part of a relative clause. Require a request ending.
  if (keys.has('contact') && /登録(?:して(?:ください|ほしい)?|したい|する)$/u.test(normalized)) acts.add('create');
  if (/新規[^。?!]{0,24}を(?:入れて|入れる|登録して)/u.test(normalized)) acts.add('create');
  if (keys.has('draft') && /\b(?:leave|keep|deja(?:me|nos)?|guarda(?:me|nos)?)\b.*\b(?:in drafts|en borradores|as a draft|como borrador)\b/.test(normalized))
    acts.add('create');
  if (keys.has('draft') && /\b(turn|convert|convertir|convierte)\b|下書き(?:に|保存|として保存)|保存して/.test(normalized)) acts.add('create');
  if (keys.has('mail') && /\b(stop receiving|deja de recibir|dejar de recibir)\b|配信を(?:停止|止め)/u.test(normalized))
    acts.add('unsubscribe');
  if ((keys.has('mail') || keys.has('message')) && /\b(?:undo|reverse|deshacer|anular)\b.*\b(sent|sending|envio|enviado)\b/.test(normalized)) acts.add('recall');
  if (keys.has('subscription') && /\b(stop|cancel|end|remove|opt|cancelar|cancela|anula|anular|baja)\b|止め|解除/.test(normalized)) acts.add('unsubscribe');
  if (acts.has('unsubscribe')) acts.delete('recall');
  if (/\bunflag\b/.test(normalized)) keys.add('flag');
  if (keys.has('flag') && /\b(put|add|set|mark|pon|marca|desmarca|quitar)\b|付け|設定|立て/.test(normalized)) acts.add('organize');
  if (keys.has('chat') && acts.has('post')) acts.delete('delete');
  if (acts.has('edit') && /\b(name|title|heading|nombre|titulo|encabezado)\b|名前|名称|名を|タイトル/u.test(normalized)) acts.add('rename');
  if (acts.has('edit') && keys.has('category') && /\b(?:colou?r|red|green|blue|yellow|rojo|verde|azul|amarillo)\b|色/u.test(normalized)) acts.add('recolor');
  if (keys.has('category') && /\b(assign|apply|add|give|set|put|asigna|asignar|anade|aplica|pon|quita|elimina)\b|付け|つけ|外し|設定|割り当/.test(normalized) &&
      (keys.has('mail') || keys.has('message'))) acts.add('organize');
  if (keys.has('category') && /\b(?:colou?r|tono)\b|色/.test(normalized) &&
      /\b(?:another|different|otro|nuevo|change|give|cambiar|cambia|pon)\b|変更|変え|色に/.test(normalized)) acts.add('recolor');
  // A message's categories and the category definition have different owners.
  if (keys.has('category') && /\b(?:this|that|selected|el|este|ese|aquel)\s+(?:e-?mail|correo)\b|(?:この|その|選択した)メール/u.test(normalized) &&
      !/\b(?:colou?r|tono)\b|色/.test(normalized)) keys.add('message');
  if (keys.has('category') && /(?:赤|青|緑|黄|紫|橙|黒|白|ピンク|オレンジ)(?:色)?に(?:変え|変更|し)/.test(normalized)) acts.add('recolor');
  if (keys.has('category') && keys.has('message') && /\b(?:leave|keep|deja|dejar|manten|conserva)\b/.test(normalized)) acts.add('organize');
  if (keys.has('category') && (acts.has('edit') || acts.has('create')) && keys.has('message')) acts.add('organize');
  if (acts.has('react') && /\btake\b.*\boff\b/.test(normalized)) acts.add('unreact');
  if (acts.has('react') && (acts.has('delete') || /\b(undo|deshacer|retirar)\b/.test(normalized) || acts.has('recall') || /解除|外し|外す/.test(text))) acts.add('unreact');

  if (keys.has('folder') && /^(?:give me|dame)\b.*\b(?:new|nuev[ao])\b/.test(normalized)) acts.add('create');
  if (!noDelivery && keys.has('mail') && /\b(?:let .+ know|notify|inform|avisa\w*|informa\w*)\b.*\b(?:by|via|por)\b.*\b(?:email|e-mail|correo)\b/u.test(normalized))
    acts.add('send');

  // Naming has a direct object and a result value. "Call" on its
  // own can instead refer to a meeting or a phone call.
  const nameable = ['task', 'bucket', 'plan', 'step', 'folder', 'note', 'list', 'item', 'category'].some(k => keys.has(k));
  const nameResult = /\b(?:ponle|dale) value a\b|\b(?:debe|tiene que) llamarse\b|を\s*value\s*に(?:変更|変え)|^(?:call|name|title|llama(?:r)?(?: a)?|nombra) (?:the|this|that|my|our|esta|este|esa|ese|mi|la|el)\b|\b(?:ponle|dale|asigna|give)\b.*\b(?:nombre|titulo|name|title)\b|(?:名|名称|タイトル|名前)を.+(?:にし|に変更|とし)|(?:という|の)(?:名称|名前|タイトル)にし|と名付け/u.test(normalized);
  // In a named task component, changing X to Y supplies the replacement label.
  if (keys.has('step') && /\b(?:change|cambiar?) (?:the|this|el|este) (?:step|paso) .+ (?:to|por) .+/.test(normalized)) acts.add('rename');
  if (nameable && nameResult && !acts.has('create')) acts.add('rename');
  if (keys.has('task') && /\bcross\b.*\boff\b|\b(?:tachar|tacha|terminar|termina)\b|完了に|済みに/u.test(normalized)) acts.add('complete');
  if (keys.has('comment') && (keys.has('excel') || keys.has('planner')) && /^(?:put|place|pon|coloca)\b/.test(normalized)) acts.add('post');
  if (keys.has('onenote') && /\bgive\b.*\b(?:a new|another) (?:section|page|notebook)\b/.test(normalized)) acts.add('create');
  if (keys.has('comment') && /コメント(?:を(?:入れ|付け|残)|し|する)/.test(normalized)) acts.add('post');
  if (keys.has('comment') && (acts.has('create') || /^(?:comment|comenta)\b/.test(normalized))) acts.add('post');
  if (acts.has('reply') && (keys.has('channel') || keys.has('post')) && acts.has('mention')) keys.add('reply');
  if (keys.has('chat') && (keys.has('channel') || keys.has('post') || keys.has('reply')) &&
      /\b(?:pass|share|comparte|compartir|pasar?|manda)\b|転送|共有して/u.test(normalized)) acts.add('forward');
  if (keys.has('chat') || keys.has('channel')) {
    if (/^message (?!from\b|in\b|with\b|about\b|to\b)[a-z]+ (?:in|on|via|using)\b/.test(normalized)) acts.add('post');
    // Creating a chat or channel does not imply sending a message there.
    if (acts.has('send') || acts.has('create') && (keys.has('message') || keys.has('post') ||
        /\b(?:write|compose|escribe|redacta)\b|書いて/u.test(normalized))) acts.add('post');
  }
  // Separate addressing a message from preparing an unsent reply.
  if (!noDelivery && !keys.has('draft') && !keys.has('reply') &&
      (/^e-?mail\s+(?!(?:is|was|with|from|my|this|that|the|a|an|about|saying)\b)\S+\s+(?:a |an |my |the )?(?:new |short |quick )?(?:message|note|saying|about|that)\b/.test(normalized) ||
       /メール(?:で|にて)(?:お?知らせ|連絡|伝え|通知)(?:し|て)/.test(normalized))) acts.add('send');
  if (keys.has('draft') && keys.has('reply') &&
      /\b(?:leave|keep|deja|dejar|guarda|guardar)\b|下書き(?:に|保存|として)/.test(normalized) &&
      !/\b(?:existing|saved|previous|anterior|existente|guardad[ao])\b|既存|保存済/.test(normalized)) {
    acts.add('reply');
    acts.delete('edit');
  }
  if (!noDelivery && /^email\s.*\bto\b/.test(normalized)) acts.add('send');
  if (/^draft\s/.test(original)) acts.add('create');
  if (acts.has('forward') && keys.has('draft') && /\b(?:as (?:an? )?(?:unsent )?draft|como borrador)\b/u.test(normalized))
    acts.add('create');
  if (keys.has('reply') && acts.has('create')) acts.add('reply');
  // In noun phrases, post/reply/reaction describe an existing object.
  if (/\b(?:this|that|the|a|channel|chat|teams|my|last|previous) post\b/.test(normalized) && !/\b(?:publish|announce|send|write)\b/.test(normalized)) acts.delete('post');
  if (/\b(?:this|that|the|a|channel|my|last|previous) reply\b/.test(normalized) && !acts.has('create')) acts.delete('reply');
  if (!acts.has('unreact') && /\b(?:my|the|a|this|that) reaction\b/.test(normalized) && !acts.has('create')) acts.delete('react');
  const stateQuestion = !insertStep && /^(?:[¿]?(?:tiene[n]?|hay|esta[n]?|existe|tengo|es|fue|se puede|tendria|trae|incluye|has|are|can we|does|do i|is there|could i|would i)\b)|(?:ある|ついてる|済み|完了|有効|です|ます|された|設定中)[?？]?$|(?:あるか|なのか|できるか|付いてい|か確認|か教え)/u.test(normalized);
  // State transitions carry a result value (e.g. checked, hidden or
  // 100%). A question about that state must stay in the read branch.
  if (keys.has('worksheet') && /^give me (?:a|another) new (?:excel )?(?:worksheet|sheet|tab)\b/.test(normalized)) acts.add('create');
  if (/^(?:i'd|i would|we'd|we would) like (?:the|a|my)\b/.test(normalized)) acts.delete('react');
  const transition = /\b(?:apply|give|set|mark|tick|put|make|turn|switch|change|leave|raise|asigna|pon|coloca|deja|marca|sube|ajusta|establece|cambia)\b|設定|変え|変更|にして|にする|付けて|立てて/u.test(normalized);
  // Past participles and completion percentages are properties unless
  // a transition verb governs them. Imperatives such as "finish" stand alone.
  if (transition || /\b(?:dar? por|considerar?|declare)\b/.test(normalized)) {
    if ((keys.has('task') || keys.has('step')) &&
        /\b(?:complete|completed|finished|done|finalizad[oa]|completad[oa]|terminad[oa]|acabad[oa]|hech[oa])\b|完了|終了|済みに/u.test(normalized)) acts.add('complete');
    if (keys.has('task') && /\b100\s*(?:%|percent|por ciento)|(?:進捗|完了).*100%/.test(normalized)) acts.add('complete');
    if (keys.has('step') && /\b(?:checked|unchecked|check ?mark|tick|marca de verificacion|marcad[oa]|desmarcad[oa])\b|チェック(?!リスト)/.test(normalized)) {
      acts.add('check');
      acts.delete('create');
    }
    if (keys.has('chat') && /\b(?:invisible|hidden|ocult[oa])\b|非表示/.test(normalized)) acts.add('hide');
    if (keys.has('category') && /\b(?:colou?r|red|blue|green|yellow|purple|rojo|azul|verde|amarillo|morado)\b|色/.test(normalized)) acts.add('recolor');
    if (keys.has('flag')) acts.add('organize');
    if (/\b(?:nombre|titulo|como se llama|name|title)\b/.test(normalized) && !acts.has('create')) acts.add('rename');
    if (/\b(?:preparad[oa]|list[oa]|guardad[oa])\b/.test(normalized) && keys.has('mail')) acts.add('create');
  }
  if (keys.has('step') && acts.has('complete')) acts.add('check');
  // A color given at creation is an initial property, not a second
  // command to edit a category or to apply one to a message.
  if (keys.has('category') && !keys.has('message') && acts.has('create') &&
      /\b(?:new|create|make|set up|nuev[ao]|crear?|agregar?)\b|新規|作成/u.test(normalized)) {
    acts.delete('recolor');
    acts.delete('organize');
  }
  // Inspection governs the embedded verb ("verify ... disabled").
  // Ticking a checklist step has a distinct imperative sense of "check".
  // Spanish pasar + indirect object is a retrieval verb for a
  // collection or artifact. Moving a meeting needs a destination time.
  const handoff = /^(?:pasa|trae|da)(?:me|nos) (?:la |el |los |las |una? )?(?:lista|listado|grabacion(?:es)?|transcripcion(?:es)?|informes?|horas|detalles|mensajes?|correos?)\b/u.test(normalized);
  const retrieval = handoff || /^(?:look for|look up|retrieve|fetch|pull up|recupera|obten|revisa|consulta)\b/.test(normalized) &&
    !(keys.has('mail') && acts.has('recall') || keys.has('draft') && acts.has('edit'));
  // The change contract takes one step. Inspecting a collection must
  // never bind the whole checklist to a single-step transition.
  const stepCollection = keys.has('step') && /\b(?:steps|subtasks|pasos|subtareas)\b|ステップ一覧/.test(normalized);
  const inspectObject = retrieval || /^(?:identify|find out|verify|inspect|look at|comprueba|averigua|verifica|consulta|mira)\b/u.test(normalized) ||
    /^check\b/.test(normalized) && (!keys.has('step') || stepCollection ||
      /\bchecklist\b/.test(normalized) && !/\b(?:step|entry|item)\b/.test(normalized)) && !/\boff\b/.test(normalized);
  const readContent = !acts.has('unhide') && /(?:並べて|列挙して|一覧(?:にし(?:て|たい)|で|表示して)|探して|検索して|抽出して|読んで|読ませて|読み上げ(?:て|たい)?|表示して|教えて|見せて|調べて|確認して)(?:ください|下さい|ほしい)?[。.!]?$/.test(normalized);
  const inspection = readContent || inspectObject || /^(?:check|see|determine|confirm|revisa)\s+(?:whether|if|that|si|que|el estado)\b|か(?:どうか|知りたい|確認|調べ)/u.test(normalized);
  const stateTime = /(?:作成|変更|チェック|更新|削除|追加|完了)(?:した|された)?(?:日|日時|時間|時刻)|(?:はいつ|いつ.*(?:した|された))/u.test(normalized);
  const question = /(?:どこ|誰|どれ|何|いつ|どう)[^。?!]*[?？]$/u.test(normalized) || keys.has('count') && /(?:教え|表示|数え|調べ|知りたい)/.test(normalized) || /^(?:how (?:much|far|often|many|long)|¿(?!puedes\b|podrias\b|quieres\b))|(?:何(?:件|人|個|回)|いくつ|どこまで|どれだけ|いつから|どんな|どうなっ)|(?:た|る|い|す|か)\?$/u.test(normalized);
  const inquiry = question || stateTime || stateQuestion || inspection || /^(?:[¿]?(?:can i|may i|could i|am i|are we|is|does|has|was|were|puedo|puede|se puede|es posible|esta permitido|como puedo)\b)|\b(?:possible|supported|supports|ability|permission|permissions|allowed|permitido|permite|posible)\b|可能|でき(?:ますか|るか|る？)|対応して|可否|権限|許可/u.test(normalized);
  const specific = scopedChange(request);
  // Only these complete directives use a negative word to name a state.
  const stateText = specific === 'tasks.planner.moveUnassigned' ? normalized.replace(/sin asignar|未割り当て/u, 'unassigned') :
    specific === 'teams.markUnreadAfter' ? normalized.replace('no leidos', 'unread') : normalized;
  const polarity = stateText.replace(shortResponse, 'response')
    // In a reported attendance response the negation belongs to the
    // attendee. Preserve the recipient for the calendar conflict check.
    .replace(/^(dile|di|avisa|responde|contesta|comunica|confirma(?:le)?) (a(?:l)? [^.?!]+? que) no (?=asistire|puedo asistir|voy a asistir)/u, '$1 $2 ')
    .replace(/\b((?:responde|contesta|dile|di)(?: al organizador)? que) no\b/g, '$1')
    .replace(/\b(?:without|no|sin) (?:any |sending |enviar )?(?:invit\w*|guests|attendees|asistentes|participants|participantes)\b/g, '')
    .replace(/\b(?:without|sin) (?:attachments?|adjuntos?|archivos adjuntos|copies|cc|copias)\b/g, '')
    .replace(/履歴(?=の[^。!?]{0,24}(?:フォルダ|ファイル|メール))/gu, '値')
    .replace(/招待(?:状)?(?:を|は)?(?:せず|なし|しない|不要)/g, '');
  const enumerate = /\b(?:make|give me|prepare|compile|haz|dame|prepara) (?:a list of|an inventory|un inventario|una lista de)\b/.test(normalized) &&
    !keys.has('todo') && !keys.has('planner');
  const prerequisite = /\b(?:before|prior to|antes de)\b|前に/u.test(request) &&
    /[?¿]|(?:check|see|find|show|dime|ver|busca|comprueba)\b|確認|見て|調べ|教えて/u.test(request);
  const readOnly = prerequisite || describesAction(polarity) || inquiry || enumerate || /^(?:[¿]?(?:what|when|where|which|who|whose|why|did|has|have|should|show|tell me|let me see|see|know|look up|list|find|search|read|view|que|quienes?|cual|cuales|cuando|cuant[oa]s?|donde|muestrame|muestra|ver|busca|lee|ensename|dime|consulta)\b|how\s+(?:many|did|long|has))|\b(?:never|do not|don't|without|sin|no)\b|(?:した(?:の|か|時|履歴|？|$)|された(?:の|か|時|履歴|？|$)|している|ですか|見せ|確認|読みたい|知りたい|見たい|しない|せず|しなく|履歴)/u.test(polarity);
  // A descriptive adjective or an object is insufficient evidence for a change.
  const draftConflict = !readOnly && keys.has('draft') && acts.has('edit') && acts.has('create') &&
    /\b(?:new|fresh) (?:email )?draft\b|\b(?:nuevo borrador|borrador nuevo)\b|(?:新しい|新規の?)下書き/u.test(normalized);
  if (acts.has('edit') && keys.has('draft')) acts.delete('create');
  const existingNotebook = keys.has('notebook') && keys.has('note') && !keys.has('page') && !keys.has('section') &&
      /\b(?:existing|already|into|in|to|al|en)\b|既存/.test(normalized) && !/bloc de notas/.test(normalized);
  if (keys.has('event') && !keys.has('chat')) acts.delete('quote');
  if (keys.has('notebook') && !keys.has('sharepoint') && !/共有(?:する|したい|して)/.test(normalized)) acts.delete('share');
  // A content predicate binds a channel name to the mail being searched.
  // Keep both targets for unresolved alternatives and all change requests.
  if (readOnly && keys.has('mail') && keys.has('channel')) {
    const residual = normalized.replace(
      /\b(?:emails?|mail) (?:mentioning|containing) (?:the |a )?(?:teams )?channel[?]?$|\bcorreos? que (?:mencion[ae]n?|contienen?) (?:el |un )?canal(?: de teams)?[?]?$|(?:teamsの?)?(?:チャネル|チャンネル)を含むメール(?=(?:を)?(?:検索|探|見せ|表示|調べ|確認|一覧)?(?:し|っ)?(?:て|る)?(?:ください)?[?？]?$)/u,
      ' ',
    );
    // Remove only the bound object. A second target still needs clarification.
    if (residual !== normalized) {
      const remaining = dimensions(residual);
      if (!remaining.has('channel') && !remaining.has('team') && !remaining.has('teams')) {
        keys.delete('channel');
        keys.delete('teams');
        keys.delete('team');
      }
    }
  }
  if (readOnly) acts.clear();
  // A request for a specific change should never fall back to a nearby read.
  // Some verbs also describe state or inspection (check, complete, like).
  const virtualEvent = keys.has('webinar') || keys.has('townhall');
  // A recording, transcript or attendance report belongs to a meeting
  // but deleting or moving it is never a change to the meeting itself.
  const artifact = keys.has('recording') || keys.has('transcript') || keys.has('attendance') && keys.has('report');
  const calendarAction = artifact || keys.has('room') ? undefined : calendarIntent(normalized, acts, readOnly, virtualEvent);
  // A non-default calendar has its own consent and identity. Do not
  // substitute a default calendar when the requested owner is absent.
  const otherCalendar = (keys.has('calendar') && keys.has('named')) || /\b(?:(?:other|another|secondary|additional|named|non-default) calendar|otro calendario|calendario (?:secundario|adicional))\b|(?:別の|他の|既定以外の)(?:予定表|カレンダー)/u.test(normalized);
  // A qualifying noun without a reliable title or explicit default
  // is insufficient evidence for a change on the primary calendar.
  const uncertainOwner = !otherCalendar && /\b(?:on|from|in|to) (?:my|the) (?!(?:outlook|primary|default|main|regular|usual|personal) calendar\b)[\p{L}\d-]+ calendar\b/u.test(request);
  const calendar = calendarAction && (uncertainOwner || keys.has('shared') || keys.has('group') || keys.has('reminder') ? 'unsupported' :
    (otherCalendar ? 'named.' : '') + calendarAction);
  const newPage = /\b(?:create|make|start|crear?|haz|inicia) (?:a |the |una? |la )?(?:new |nueva |onenote )?(?:page|pagina)\b|\b(?:new|fresh|another|create|start|nueva|otra|crear?)\s+(?:onenote |de )?(?:page|pagina)\b|新(?:規|しい)ページ|ページを(?:作成|作っ)/.test(normalized);
  const append = !newPage && /\b(?:append|appendix|paragraph|at the (?:end|bottom)|(?:at|to) the foot|existing (?:\w+ )?page|pagina existente|al pie|notes? to|line to|text to|texto a|parrafo|al final|texto|page content)\b|追記|書き足|付け足|最後に|末尾|最下部|既存のページ|文章|段落|テキスト/u.test(normalized);
  if (append && keys.has('page') && !readOnly && /\bappend\b|追記|書き足/.test(normalized)) acts.add('create');
  const document = !readOnly && (homeDocument(normalized, keys, acts) || workbookChange(normalized, keys, acts));
  const directed = !!specific || !!document || !!calendar || ['share', 'disable', 'hide', 'unhide', 'delete', 'rename', 'create', 'edit', 'move', 'react', 'unreact', 'forward', 'send',
    'recolor', 'quote', 'mention', 'unsubscribe', 'recall', 'organize'].some(verb => acts.has(verb)) ||
    (acts.has('complete') && keys.has('task')) || (acts.has('check') && keys.has('step')) ||
    (acts.has('reply') && (keys.has('mail') || keys.has('draft') || !acts.has('post'))) || (acts.has('post') && (keys.has('chat') || keys.has('channel') || keys.has('comment')));
  // When two nouns occur, distinguish a container for tasks from an
  // individual task inside that container. Never resolve by grant ordering.
  const containerTarget = /\b(list|lista|bucket|deposito|cubo) (of|for|de|para) (tasks?|tareas?)\b|タスク(?:用の?|の)?(?:リスト|バケット)/.test(normalized);
  const taskTarget = (containerTarget ? ['list', 'bucket'] : ['step', 'comment', 'task', 'bucket', 'list', 'plan'])
    .find(key => keys.has(key));
  const multipleRules = keys.has('rule') && /\b(rules|reglas|every|each|all|cada|todas)\b|全部|すべて|全て|一括|複数/.test(normalized);
  const bulk = multipleRules || /\b(?:mass|all|every|multiple|todos|todas|cada|varios|varias)\s+(?:my |the |mis |los |las )?(?:emails?|messages?|tasks?|contacts?|correos?|mensajes?|tareas?|contactos?)\b|一括|すべての(?:メール|タスク|連絡先)|全件/u.test(normalized);
  // Distinguish a folder for contacts from a contact placed in a folder.
  const inFolder = /\bcontacto?\b.*\b(?:to|in|into|inside|en|a|dentro)\b.*\b(?:folder|carpeta)\b|フォルダー?.*連絡先/u.test(normalized);
  const contactFields = normalized.replace(/\baddress book\b|アドレス帳/gu, '');
  const unsupportedField = /\b(?:phone|address|mobile|telephone|email|company|birthday|telefono|direccion|movil|correo|empresa|cumpleanos)\b|電話|住所|アドレス|会社|誕生日/u.test(contactFields);
  const contactAction = unsupportedField ? undefined : keys.has('folder') ?
    inFolder ? acts.has('create') && 'createInFolder' :
    acts.has('rename') ? 'renameFolder' : acts.has('create') && (keys.has('child') ? 'createChildFolder' : 'createFolder') :
    acts.has('rename') ? 'update' : acts.has('delete') ? 'delete' : acts.has('create') && 'create';
  const draftVariant = directed && !readOnly && !calendar
    ? quotedDraft(normalized, keys, acts, noDelivery) : undefined;
  // Keep independent bulk and account checks. Only the bound recipient
  // quantifier (or the noun for a forward draft) has a different role.
  const policyRequest = specific ? stateText : draftVariant === 'mail.createReplyAll' ? request.replace(replyAll, 'reply') :
    draftVariant === 'mail.createForward' ? request.replace(/\b(?:reenvio|forwarding)\b/u, 'forward') : request;
  // Both quotes and naming clauses mask titles. After identifying a
  // calendar command, use original nouns only to veto a conflicting target.
  const targets = calendarAction && normalized !== original ? dimensions(original) : keys;
  const outcome = withdrawn(request) ? 'paused' : (artifact || stepCollection && acts.has('check')) && directed ? 'unsupported' : calendarAction === 'statement' ? 'paused' :
    draftConflict || calendarAction === 'conflict' || calendarAction && (targets.has('webinar') || targets.has('townhall')) ? 'ambiguous' :
    disposition(policyRequest, { keys, acts, directed, calendar, readOnly, bulk, noDelivery });
  return { keys, acts, outcome, specific, draftVariant, contactAction, document, readOnly, directed, noDelivery, taskTarget, calendar, append, filing, bulk, existingNotebook };
}

type Intent = ReturnType<typeof intent>;
const annotations: Record<string, string> = {
  'calendar.work.recurrences': 'remote hours', 'calendar.personal.default': 'primary',
  'meetings.transcripts.content': 'speech', 'meetings.attendance.report': 'count detail',
  'meetings.attendance.reports': 'count', 'meetings.online.find': 'link',
  'mail.folders.get': 'count unread', 'mail.messages.status': 'subscription draft', 'mail.messages.targets': 'flag category',
  'people.contacts.image': 'photo', 'people.contacts.folderImage': 'photo',
  'people.profile.image': 'photo', 'people.profile.sizes': 'photo', 'people.contacts.photo': 'size',
  'people.contacts.folderPhoto': 'size', 'people.profile.photo': 'size',
  'people.reporting.directReports': 'direct',
  'people.lists.list': 'distribution', 'people.lists.get': 'distribution',
  'calendar.personal.view': 'event', 'calendar.personal.namedView': 'event',
  'calendar.personal.instances': 'event', 'calendar.personal.namedInstances': 'event',
  'tasks.todo.references': 'link task', 'tasks.todo.tasks': 'list container', 'tasks.planner.bucketTasks': 'container',
  'files.drive.item.children.list': 'folder container', 'files.drive.root.children.list': 'folder',
  'people.contacts.inFolder': 'container', 'teams.joined': 'member',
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
  if (['get', 'event', 'namedEvent', 'page', 'notebook', 'group', 'section', 'step', 'reference', 'attachment']
    .includes(path.at(-1)!)) keys.add('detail');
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
  if (!query.keys.has('detail') && many) score += 1;
  if (query.keys.has('detail') && !many && keys.has('detail')) score += 2;
  if (source === 'teams' && query.keys.has('chat') && !query.keys.has('member') && keys.has('member')) score -= 3;
  if (source === 'teams' && query.keys.has('chat') && keys.has('message')) score += 2;
  if (query.keys.has('sizes') && many && keys.has('sizes')) score += 2;
  if (query.keys.has('member') && keys.has('member')) score += 2;
  for (const key of keys) {
    if (key !== source && !query.keys.has(key)) score -= 1.5;
  }
  return Math.max(0, score);
}

export function changeIntent(query: Intent, id: string, contextMatched = false) {
  const { source, verb, target, keys } = profile(id);
  const { keys: nouns, acts } = query;
  // A matching noun or an enabled right cannot supply missing action evidence.
  if (!query.directed) return false;
  if (query.outcome !== 'normal') return false;
  if (query.specific || requiresDirective(id)) return query.specific === id;
  if (query.document || id.endsWith('InRoot') || source === 'excel') return query.document === id;
  if (query.calendar === 'standalone') return id === 'meetings.online.create';
  if (query.calendar) return source === 'calendar' && id.slice('calendar.'.length) === query.calendar;
  if (source === 'calendar' || !acts.size) return false;
  const has = (key: string) => nouns.has(key);
  if (source === 'people') return has('contact') && !has('group') && !has('shared') && !has('photo') &&
    !has('files') && !has('sharepoint') && id === 'people.contacts.' + query.contactAction;
  if (query.draftVariant && source !== 'mail') return false;
  const command = verb === 'add' || verb === 'append' ? 'create' : verb;
  if (!(acts.has(command) || (target === 'reply' && acts.has('reply') && source === 'mail'))) return false;
  if (source === 'sharepoint') {
    return has('sharepoint') && has('item') && !has('folder') && !has('files');
  }
  if (source === 'onenote') {
    if (has('folder') || query.existingNotebook) return false;
    if ((!has('onenote') && !has('notebook')) || has('sharepoint') || has('shared')) return false;
    const object = has('page') ? 'page' : has('group') && has('section') ? 'group' :
      has('section') ? 'section' : has('notebook') && !has('group') ? 'notebook' : undefined;
    return target === object && (query.append && object === 'page' ? verb === 'append' : verb === 'create');
  }
  if (source === 'todo' || source === 'planner') {
    if (has('reminder') || has('attachment') || has('link')) return false;
    if (target === 'list' && !has('todo') && !has('task')) return false;
    if (has('todo') && source !== 'todo' || has('planner') && source !== 'planner') return false;
    if (target === source || has('sharepoint') || has('onenote')) return false;
    return has(source) && target === query.taskTarget;
  }
  if (source === 'teams') {
    if (has('planner') || has('todo') || has('onenote') || has('sharepoint') || has('attachment')) return false;
    if (verb === 'post' && !has('channel') && !has('chat')) return false;
    if (!has('chat') && !has('post') && !has('channel') && !has('reply')) return false;
    if (acts.has('hide') || acts.has('unhide')) return has('chat') && !has('channel') && !has('message') &&
      (acts.has('unhide') ? verb === 'unhide' : verb === 'hide');
    const object = has('reply') && verb !== 'reply' ? 'reply' : has('post') || has('channel') ?
      (['react', 'unreact', 'forward'].includes(verb) ? 'post' : 'channel') : 'chat';
    if (target !== object || !has('chat') && !has('channel') && !has('post') && !has('teams')) return false;
    const primary = ['unreact', 'react', 'forward', 'quote', 'mention', 'reply', 'post'].find(act => acts.has(act));
    return verb === primary;
  }
  if (source === 'mail') {
    if (has('shared') || has('attachment') || has('automatic') || has('files') && !query.filing) return false;
    if (command === 'disable') return has('rule') && !has('files') && !has('sharepoint') && !has('teams') && !has('calendar');
    if (has('reaction') || has('onenote') || has('notebook') || has('rule') || has('contact') || has('reminder')) return false;
    if (has('chat') || has('channel') || has('teams') || has('post') || has('sharepoint') || has('calendar') || has('planner') || has('todo') || has('step') || has('task')) return false;
    if (query.draftVariant || id === 'mail.createReplyAll' || id === 'mail.createForward')
      return id === query.draftVariant && !has('meetings') && !has('folder') && !has('category');
    if (target === 'reply') return (has('mail') || has('draft') || has('message') || query.noDelivery) && acts.has('reply') && !has('automatic') && !has('meetings');
    if (acts.has('unsubscribe')) return command === 'unsubscribe' && (has('mail') || has('message') || has('subscription'));
    if (target === 'draft') return !acts.has('organize') && !has('flag') && !acts.has('reply') && !acts.has('send') &&
      (has('draft') || command === 'create' && (has('mail') || has('message')) && !has('folder') && !has('category'));
    if (keys.has('folder')) return has('mail') && has('folder') && !has('contact') && !has('files') &&
      !has('sharepoint') && (verb !== 'create' || (target === 'child') === has('child'));
    if (keys.has('category')) return (has('mail') || command === 'recolor') && has('category') && !has('message') &&
      (command === 'recolor' || !acts.has('organize') && !acts.has('recolor'));
    if (keys.has('note')) return has('mail') && has('note') && !has('onenote');
    if (command === 'organize') return !acts.has('recolor') && (has('message') || has('mail')) && (has('flag') || has('category'));
    if (command === 'recall' || command === 'unsubscribe') return has('mail') || has('message') || command === 'unsubscribe';
    if (command === 'move') return !has('files') && !has('contact') && !has('excel') &&
      (has('mail') || has('message') || query.filing);
    if (command === 'send') return !acts.has('recall') && !acts.has('reply') && !has('draft') && has('mail');
    return false;
  }
  // Only context-bound custom actions may opt into generic intent.
  // An unknown registered action otherwise needs an exact label or ID.
  return contextMatched && (has('task') || has('team') || has('files'));
}
