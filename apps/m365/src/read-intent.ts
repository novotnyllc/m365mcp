import { a1 } from '@m365mcp/graph/src/workbook-selection.ts';
import { maskValues } from './routing-policy.ts';

// A preference only. Discovery applies it to already eligible reads after
// checking intent. Never resolve a reference, infer access or return a result here.
type Keys = ReadonlySet<string>;

// Cross-workload discriminators. A collection quantifier applies to returned
// rows, not necessarily to the enclosing selected chat, folder or calendar.
const readFacets: Record<string, RegExp> = {
  enumerate: /\b(?:each|every|everyone|both|enumerate|more than one|cada|todo|ambos|ambas|enumer\w*|todos|todas|mas de un[ao]?)\b|各|一覧|列挙|並べ|全部|すべて|挙げ/,
  recent: /\b(?:latest|recent\w*|last (?:use(?:d)?|work(?:ed)?|open(?:ed)?)|recientes?|ultim\w*)\b|直近|最近/,
  presence: /\b(?:online status|presence|estado de conexion)\b|在席状況|在席状態/,
  selectedObject: /\b(?:this|that|selected|este|esta|ese|esa) (?:person|contact|message|item|persona|contacto|mensaje|elemento)\b|(?:この|その|選択した)(?:人|連絡先|メッセージ|[一1]件|[一1]通)/,
  primary: /\b(?:by default|por defecto)\b|通常の|標準の/,
  reminder: /\b(?:alerts?|notifications?|avisos?|alertas?|notificaciones?)\b|通知|アラート/,
  header: /\b(?:headers?|encabezados?|cabeceras?)\b|見出し|ヘッダー/,
  pinned: /\b(?:pin|pinned|fijamos|anclamos|fijad[oa]s?|anclad[oa]s?)\b|固定|ピン留め/,
  link: /\b(?:linked|hyperlinks?|vinculad[oa]s?|enlazad[oa]s?)\b|関連付け|紐付/,
  automatic: /\brespuestas? automaticas?\b|自動返信|自動返答/,
  role: /\b(?:roles?|papel|funcion)\b|役割|ロール/,
  followed: /\b(?:follow|following|followed|seguir|seguimiento|siguiendo|seguidos)\b|フォロー/,
  townhall: /\b(?:town[ -]?hall|asamblea)\b|タウンホール/,
  search: /\b(?:search|find|look up|buscar?|encontrar|encuentra)\b|探し|検索/,
};

// Read-only context, never input to change selection. Restore ownership
// across clauses and distinguish the parent of a collection from an item.
export function readEvidence(text: string, keys: Keys) {
  const facts = new Set(keys);
  const q = text.replace(/\p{Script=Latin}+/gu, part => part.normalize('NFD').replace(/\p{M}/gu, ''));
  for (const [key, pattern] of Object.entries(readFacets)) if (pattern.test(q)) facts.add(key);
  // A topic inside a message query can refer to other workloads.
  // Preserve delegated scope and container selection before narrowing.
  const mailTopic = /\b(?:e-?mail|message|correo|mensaje)s? (?:about|regarding|sobre|acerca de)\b|についてのメール/u.test(q);
  if (mailTopic && /\b(?:look|check|search) (?:in |through )?(?:my )?(?:e-?mail|mailbox)\b|\b(?:busca\w*|encuentra\w*|localiza\w*)\b/.test(q))
    facts.add('search');
  if (facts.has('delegatedInbox') && facts.has('search') &&
      /\b(?:e-?mails?|messages?|correos?|mensajes?)\b|メール(?!ボックス)/u.test(q)) facts.add('message');
  // In a mailbox search a relative clause supplies the query, not
  // another source or result type. Keep conflicting clauses and delegated
  // access separate, even when only personal mail is enabled.
  if (facts.has('mail') && facts.has('search') && !facts.has('shared') && !facts.has('delegatedInbox') &&
      !facts.has('channel') && !facts.has('chat') && !facts.has('folder') &&
      !/\b(?:and|or|then|y|o|luego)\b|または|さらに|その後/.test(q) &&
      (mailTopic || /\b(?:e-?mails?|mailbox|messages?|correos?|mensajes?) (?:that |which |que )?(?:mentions?|mentioning|contain(?:ing|s)?|mencion[ae]n?|contienen?)\b/.test(q) ||
       /(?:を含む|について触れ(?:ている|た)|に言及した)メール/.test(q)))
    return new Set(['mail', 'search', 'mailQuery']);
  if (keys.has('chat') && /[一1]件|[一1]通/.test(q)) facts.add('selectedObject');
  if (facts.has('selectedObject')) facts.add('detail');
  if ((keys.has('delegatedInbox') || keys.has('chat')) && facts.has('selectedObject')) facts.add('message');
  if (facts.has('calendar')) {
    // "Other calendars" asks for the collection that supplies a named
    // calendar, not for an event on an already selected one.
    if (/\b(?:calendars|calendarios)\b|(?:メイン|既定)以外の(?:カレンダー|予定表)/u.test(q) &&
        !facts.has('event') && !facts.has('view') && !facts.has('group') && !facts.has('shared')) {
      facts.delete('named');
      facts.delete('primary');
      facts.add('calendarCollection');
    }
    if (/\badjunt(?:aron|aste|ados?|as?)\b/.test(q)) facts.add('attachment');
  }
  if (facts.has('channel') && facts.has('direct') && /\bmembers?\b/u.test(q)) {
    facts.delete('direct');
    facts.add('member');
  }
  if (facts.has('meetings') && /\b(?:who (?:came|attended|joined)|quienes (?:asistieron|vinieron))\b|誰が(?:出|参加)/u.test(q))
    facts.add('attendance');
  // Membership has two directions. A roster belongs to a team or
  // channel. Membership of the current user selects a collection of teams.
  if ((keys.has('chat') || keys.has('channel')) && facts.has('role')) facts.add('member');
  if ((keys.has('team') || keys.has('teams')) &&
      /\b(?:(?:i am|i['’]m|soy) (?:a |un )?(?:member|miembro)|pertenezco)\b|所属している|参加中の/.test(q))
    facts.add('joined');
  if (keys.has('lookup') && /\b(?:dependen? (?:directamente )?de|reportan? a) mi\b/.test(q)) facts.add('direct');
  // A page title can mention contacts without changing the data owner.
  if (keys.has('page') && (keys.has('notebook') || keys.has('onenote'))) facts.delete('contact');
  if (keys.has('page') && /\b(?:pages|paginas)\b/.test(q)) facts.add('enumerate');
  if (keys.has('page') && /^(?:read|lee|leeme)\b|読んで|読みたい/.test(q)) facts.add('content');
  if (keys.has('mail')) {
    if (/\b(?:time ?zone|huso horario|zona horaria|reloj)\b|タイムゾーン/.test(q)) facts.add('locale');
    if (/\b(?:not (?:yet )?read|no (?:he|hemos) (?:abierto|leido))\b/.test(q)) facts.add('unread');
  }
  if (/\bdiar(?:y|ies)\b/.test(q) && (keys.has('event') || keys.has('shared'))) facts.add('calendar');
  if (facts.has('calendar')) {
    if (/\b(?:side|secondary|alternative|extra) calendar\b/.test(q)) facts.add('named');
    if (/\b(?:open slots?|gaps?|huecos?|horas libres)\b/.test(q)) facts.add('schedule');
  }
  // A pending status or a bucket label is not a second task provider.
  if (keys.has('planner') && /\bpendientes\b/.test(q) && !/\bto[ -]?do\b|やること/.test(q)) facts.delete('todo');
  if (keys.has('meetings') && /\b(?:join(?:ed)?|entraron|entrar)\b.*\b(?:leave|left|salieron|salir)\b|入退室|入室.*退室/.test(q))
    facts.add('attendance');
  if (keys.has('chat') && facts.has('pinned')) facts.add('favorites');
  if (/\b(?:compartimos|compartis|comparti[ds]\w*|in common|jointly)\b|共同(?:で|利用|編集)|共用/.test(q))
    facts.add('shared');
  if (keys.has('profile') && /\b(?:tongues?|idiomas?)\b|何語|話せる言葉/.test(q)) facts.add('languages');
  // A time of day scopes a calendar window. "This" in that phrase
  // selects the window, not one item within it.
  if (facts.has('calendar') && /\b(?:this (?:afternoon|evening|morning)|(?:esta|esa) (?:manana|tarde|noche))\b|今(?:朝|夜)|今日の(?:午前|午後)/.test(q)) {
    facts.add('view');
    facts.delete('detail');
  }
  if (keys.has('sharepoint') && keys.has('list') && /\b(?:records?|registros?)\b/.test(q)) facts.add('item');
  if (keys.has('sharepoint') && /版(?:ごと|の一覧|履歴)/.test(q)) facts.add('version');
  if (facts.has('mail') && /勤務(?:日|時間|開始|終了)|稼働日|\bworkday\b/.test(q)) facts.add('hours');
  if (facts.has('mail') && /いくつ|何個|何件/.test(q)) facts.add('count');
  if (facts.has('calendar') && /スケジュール|第?\d+週|一週間/.test(q)) facts.add('view');
  if (/ワークスペース|作業スペース/.test(q) && /車椅子|バリアフリー|定員|設備/.test(q)) facts.add('room');
  if (keys.has('calendar') || keys.has('event')) {
    if (/\b(?:periodic[oa]s?|repetid[oa]s?|recurrentes?|exceptions?|excepciones)\b|定期|例外/.test(q)) facts.add('instances');
    if (/\b(?:handouts?|enclosures?|anexos?|ficheros adjuntos)\b|配布資料|添付物/.test(q)) facts.add('attachment');
    if (/ワークスペース|作業場所/.test(q)) facts.add('room');
  }
  if (keys.has('mail') && /\b(?:business hours|working days|jornada|dias laborales)\b|勤務曜日|始業|終業/.test(q)) facts.add('hours');
  if (keys.has('root') && /onedrive/.test(q)) facts.add('files');
  if (keys.has('root') && (facts.has('files') || facts.has('drive')) && !facts.has('shared') && !facts.has('sharepoint')) {
    const basename = /\.(?:docx|pptx|txt|xlsx)\b/.test(q);
    const identity = /\b(?:by (?:file)?name|por (?:el )?nombre|exact (?:match|name)|named|called|llamad[oa])\b|という名前|名前(?:で|を指定)|ファイル名|完全一致/.test(q);
    if (basename && identity && !/\b(?:content|body|contenido|cuerpo)\b|本文|内容/.test(q)) facts.add('exactRoot');
  }
  return facts;
}

// Selection on the parent does not imply selection on every descendant.
// In Japanese the parent commonly precedes the target without whitespace.
function childCollection(text: string, parent: RegExp, child: RegExp) {
  const owner = parent.exec(text);
  if (!owner) return false;
  const tail = text.slice(owner.index + owner[0].length);
  const target = child.exec(tail);
  return !!target && /^(?:の|に|で|内|配下|直下|から|にある|に含まれる)/.test(tail) &&
    !/(?:この|その|選んだ|特定の|選択した|指定した)/.test(tail.slice(0, target.index));
}

function task(text: string, keys: Keys) {
  const planner = keys.has('planner');
  const todo = keys.has('todo');
  if (planner === todo) return;
  const item = /\b(this|that|one|specific|selected|esta|este|ese|esa|concret[ao]|seleccionad[ao])\b|この|その|選択した|指定した/.test(text);
  if (planner) {
    const assignment = keys.has('assigned') || /\b(assignees?|asignaciones?|responsables?)\b|割当|担当者/.test(text);
    if (/\b(my day|mi dia)\b|今日の予定|マイデイ/.test(text)) return 'tasks.planner.myDay';
    if (keys.has('comment')) return 'tasks.planner.comments';
    if (keys.has('goal')) return 'tasks.planner.goals';
    if (keys.has('label') || keys.has('category')) return 'tasks.planner.labels';
    if (assignment && (keys.has('delta') || /\b(updates|cambios)\b|変更分/.test(text))) return 'tasks.planner.assignedDelta';
    if (keys.has('history') || /\b(who changed|who edited|audit trail|quien modifico)\b|誰が.*変更/.test(text)) return 'tasks.planner.history';
    if (assignment && keys.has('bucket') && keys.has('container')) return;
    if (assignment) {
      if ((item && keys.has('task') && !/\b(tasks|cards|tareas|tarjetas)\b|一覧/.test(text)) ||
          keys.has('count') || /\b(assignees?|am i assigned|on this task|estoy asignad[ao]|asignad[ao]s a esta tarea)\b|担当者|担当しているか/.test(text))
        return 'tasks.planner.assignments';
      if (/\b(to me|mine|my|mis|me|a mi|tengo|tengamos)\b|自分|私/.test(text)) return 'tasks.planner.assigned';
    }
    if (keys.has('favorites')) return 'tasks.planner.favorites';
    if (keys.has('plan') && !keys.has('task') && (keys.has('recent') || /recientemente|最近/.test(text))) return 'tasks.planner.recentPlans';
    if (/\b(descriptions?|checklists?|steps|references?|descripcion|referencias?|lista de comprobacion)\b|説明|チェックリスト|参照/.test(text) && !keys.has('count'))
      return 'tasks.planner.details';
    if (keys.has('bucket') && childCollection(text, /バケット/, /タスク/)) return 'tasks.planner.bucketTasks';
    if (keys.has('bucket') && childCollection(text, /プラン|プロジェクト|ボード/, /バケット/)) return 'tasks.planner.buckets';
    if (keys.has('bucket') && /\b(what(?:['’]s| is) (?:in|inside)|contents of|que hay (?:en|dentro de)|contenido del)\b|バケット(?:の中身|内に何)/.test(text))
      return 'tasks.planner.bucketTasks';
    if (keys.has('task')) {
      if (keys.has('bucket') && (keys.has('container') || /\b(tasks|cards|tareas|tarjetas)\b/.test(text))) return 'tasks.planner.bucketTasks';
      if (keys.has('plan') && /\b(tasks|tareas|across|del plan)\b|プラン内|プラン(?:全体)?のタスク/.test(text)) return 'tasks.planner.planTasks';
      if (item || /\b(progress|priority|completion|due date|avance|prioridad|vencimiento)\b|進捗|優先度|完了日時/.test(text))
        return 'tasks.planner.task';
    }
    if (keys.has('bucket')) return item && !/\b(buckets|cubos|depositos)\b|バケット一覧/.test(text) ? 'tasks.planner.bucket' : 'tasks.planner.buckets';
    if (keys.has('plan')) return item && !/\b(plans|planes)\b|プラン一覧/.test(text) ? 'tasks.planner.plan' : 'tasks.planner.plans';
    return;
  }
  if (keys.has('step')) {
    const step = /\b(step|subtask|paso|subtarea)\b|この(?:to do\s*)?ステップ|このサブタスク/.test(text);
    return step && (item || keys.has('status') || /\b(checked|done|complete|marked|marcado|completado)\b|完了|チェック済/.test(text))
      ? 'tasks.todo.step' : 'tasks.todo.checklist';
  }
  if (keys.has('attachment')) {
    const single = /\b(attachment|adjunto|adjunta)\b|(?:この|選択した|指定した)添付/.test(text);
    return single && item ? 'tasks.todo.attachment' : 'tasks.todo.attachments';
  }
  if (keys.has('link') || /\b(references?|referencias?)\b|参照/.test(text))
    return item && !/\b(links|references|resources|recursos|enlaces|referencias)\b|一覧|どんなリソース|各リソース/.test(text) ? 'tasks.todo.reference' : 'tasks.todo.references';
  if (keys.has('list') && !keys.has('task') && /\b(lists|listas)\b|リスト(?:を)?一覧|どんなリスト|リストが(?:いくつ|ある)/.test(text)) return 'tasks.todo.lists';
  if (keys.has('list') && !keys.has('task') && item && !/\b(lists|listas)\b|一覧/.test(text)) return 'tasks.todo.list';
  if (/\b(task lists?|listas? de tareas|list owner|lists? shared)\b|タスクリスト|リストの所有者/.test(text))
    return item && !/\b(lists|listas)\b|一覧/.test(text) ? 'tasks.todo.list' : 'tasks.todo.lists';
  if (keys.has('list') && keys.has('enumerate')) return keys.has('task') ? 'tasks.todo.tasks' : 'tasks.todo.lists';
  if (keys.has('task')) {
    if (/\b(tasks|items|tareas|elementos)\b|タスク.*(?:一覧|それぞれ)|リスト(?:内|で|のタスク)/.test(text)) return 'tasks.todo.tasks';
    if (item || keys.has('status') || /\b(priority|due|completed|completion|prioridad|vencimiento|completada)\b|期限|優先度|完了/.test(text)) return 'tasks.todo.task';
  }
}

function notes(text: string, keys: Keys) {
  const shared = keys.has('shared');
  const pick = (name: string) => shared ? 'onenote.shared' + name.charAt(0).toUpperCase() + name.slice(1) : 'onenote.' + name;
  if (keys.has('page')) {
    if (/\b(plain text|text|body|contents?|written|says|texto|contenido|cuerpo|dice|pone)\b|本文|テキスト|書いてある|書かれ|内容/.test(text)) return pick('text');
    if (childCollection(text, /セクション/, /ページ/) || /\b(pages|paginas|titles|titulos)\b|一覧|ページ名/.test(text)) return pick('pages');
    if (keys.has('content') && !keys.has('detail')) return pick('text');
    if (keys.has('detail') || /\b(title|creation|modified|edited|created|titulo|modifico|edito|creacion)\b|作成日|更新日|編集され|タイトル/.test(text)) return pick('page');
    return;
  }
  if (keys.has('group')) {
    // A group within a group is a child group. A section group in a
    // notebook is a container, distinct from its member sections.
    if (/\b(?:groups?|grupos?)\b.*\b(?:inside|in|under|within|contains?|holds?|dentro|de|en|contiene[n]?)\b.*\b(?:groups?|grupos?)\b|グループ.*グループ/.test(text))
      return pick('childGroups');
    // Remove the compound parent noun before testing for an
    // independent section noun, even with intervening modifiers.
    const members = text.replace(/\b(?:section groups?|grupos? de secciones)\b/g, '');
    if (/\b(sections|secciones)\b/.test(members) || childCollection(text, /グループ/, /セクション(?!グループ)/))
      return pick('groupSections');
    if (/\b(?:section groups?|grupos? de secciones)\b/.test(text) && keys.has('notebook') &&
        !/\b(?:nested|subgroups?|anidados?)\b/.test(text) || /ノートブック.*セクショングループ/.test(text)) return pick('notebookGroups');
    if (/\b(?:group|grupo)\b.*\b(?:groups|grupos)\b/.test(text)) return pick('childGroups');
    if (keys.has('child') || /\b(subgroups?|subgrupos?)\b|入れ子|サブグループ/.test(text)) return pick('childGroups');
    if (/\b(sections (?:inside|in|under|of|belong to|does|are in)|secciones (?:hay )?(?:dentro|en|del|contiene))\b|グループ(内|の|配下).*セクション/.test(text)) return pick('groupSections');
    if (keys.has('detail') && !/\b(groups|grupos)\b/.test(text)) return pick('group');
    return pick('notebookGroups');
  }
  if (keys.has('section')) return keys.has('detail') && !/\b(sections|secciones)\b/.test(text) ? pick('section') : pick('notebookSections');
  if (keys.has('notebook')) return keys.has('detail') && !/\b(notebooks|blocs)\b/.test(text) ? pick('notebook') : pick('notebooks');
}

// A location and its library are separate from list schemas, content types
// and item fields. A missing library must never fall back to another origin.
export function libraryIntent(text: string): string | null | undefined {
  const library = /\b(librar(?:y|ies)|bibliotecas?)\b|ライブラリ/.test(text);
  const folder = /\b(folders?|carpetas?)\b|フォルダ/.test(text);
  const item = /\b(files?|archivos?|ficheros?)\b|ファイル/.test(text);
  if (!library && !(folder || item)) return;
  if (!library && /\b(?:chat|channel|canal|posts?|messages?|mensajes?|mail|correo|onedrive)\b|チャット|チャネル|メール|投稿/.test(text)) return;
  if (/\b(columns?|fields?|content types?|columnas?|campos?|tipos? de contenido|list (?:and|or)|lista (?:y|o)|lists|listas)\b|列|フィールド|コンテンツタイプ|リスト/.test(text)) return;
  const team = /\b(teams?|equipos?)\b|チーム/.test(text);
  const group = /\b(groups?|grupos?)\b|グループ/.test(text);
  const site = /\b(sites?|sitios?|sharepoint)\b|サイト|シェアポイント/.test(text);
  const origins = Number(team) + Number(group) + Number(site);
  if (origins > 1 || /\b(shared with me|compartid[ao]s? conmigo)\b|自分と共有/.test(text)) return null;
  if (!origins) return;
  if (/\b(contents?|download|sharing links?|contenido|descargar?|enlaces?|onedrive)\b|本文|共有リンク|ダウンロード/.test(text)) return null;
  const root = /\b(top[ -]level|root|primer nivel|ra[ií]z)\b|最上位|ルート|直下/.test(text);
  const origin = team ? 'files.teams.' : group ? 'files.shared.' : 'files.sharepoint.';
  const navigate = /\b(?:browse|navigate|explore|drill|explorar?|navegar?|recorrer|recorre)\b|たど|辿|参照|探索/.test(text);
  if (root && library) return origin + (navigate ? 'browse' : 'root');
  const metadata = /\b(?:inspect|metadata|size|details?|modified|timestamp|detalles?|tamano|tamaño|metadatos|modificaci[oó]n)\b|詳細|サイズ|更新日時|メタデータ/.test(text);
  const children = /\b(?:children|subfolders?|subcarpetas?|inside|within|dentro|files|archivos|ficheros)\b|フォルダー?(?:内|の中|直下)|サブフォルダ/.test(text);
  // A selected SharePoint list item uses listId/itemId. Do not silently
  // exchange that selection for a driveId/driveItemId pair.
  if (site && item && /\b(?:item|elemento|registro)\b|項目|アイテム/u.test(text)) return;
  if (folder && (children || navigate)) return origin + 'children';
  if ((item || folder) && metadata) return origin + 'get';
  if (!library) return;
  const primary = /\b(default|predeterminad[oa])\b|既定/.test(text);
  if (primary) return site ? 'files.sharepoint.default' : group ? 'files.shared.library' : null;
  if (/\b(libraries|bibliotecas)\b|ライブラリ(?:名)?(?:の|を)?一覧|(?:どんな|どのような|利用できる)(?:ドキュメント)?ライブラリ/.test(text))
    return team ? 'files.teams.libraries' : site ? 'files.sharepoint.libraries' : null;
  if (group) return 'files.shared.library';
  if (team) return 'files.teams.libraries';
  if (/ライブラリ名/.test(text)) return 'files.sharepoint.libraries';
}

function site(text: string, keys: Keys) {
  const list = /\b(lists?|libraries|library|listas?|bibliotecas?)\b|リスト|ライブラリ/.test(text.replace(/^(?:list|lista) /, ''));
  const specific = keys.has('detail') || /\b(this|one|specific|este|esta|una sola)\b|この|特定の/.test(text);
  const column = keys.has('column') || /\b(fields?|campos?)\b|フィールド|列名/.test(text);
  if (/\b(taxonomy|term store|terms?|taxonomia|terminos?)\b|用語/.test(text)) {
    if (keys.has('languages') || keys.has('locale')) return 'sharepoint.taxonomy.languages';
    if (keys.has('child') || /\b(narrower|subterms|secundarios|subterminos)\b|子用語/.test(text)) return 'sharepoint.taxonomy.children';
    const set = /\b(term sets?|conjuntos? de terminos)\b|用語セット/.test(text);
    if (/\b(reuse|reused|relations?|relationships?|pinning|reutiliza|relaciones)\b|再利用|関連付け/.test(text))
      return set ? 'sharepoint.taxonomy.relations' : 'sharepoint.taxonomy.termRelations';
    if (set && !/\b(terms in|terminos del)\b|セット内の用語/.test(text))
      return specific && !/\b(sets|conjuntos)\b/.test(text) ? 'sharepoint.taxonomy.set' : 'sharepoint.taxonomy.sets';
    if (keys.has('group')) return specific && !/\b(groups|grupos)\b/.test(text) ? 'sharepoint.taxonomy.group' : 'sharepoint.taxonomy.groups';
    if (keys.has('label') || specific) return 'sharepoint.taxonomy.term';
    if (keys.has('root')) return 'sharepoint.taxonomy.terms';
    return;
  }
  if (!list && keys.has('site') && !keys.has('page') &&
      /\b(?:view(?:s|ed)?|visits?|visitors?|visita\w*|vieron)\b|閲覧|訪問/.test(text) &&
      /\b(?:(?:7|seven|siete) (?:days|dias)|ultima semana)\b|(?:7|七)日間|直近一週間/.test(text))
    return 'sharepoint.sites.weekViews';
  if (keys.has('site') && keys.has('child') && !list && !keys.has('page')) return 'sharepoint.sites.children';
  if (/\b(subsites?|subsitios?)\b|サブサイト/.test(text)) return 'sharepoint.sites.children';
  if (keys.has('followed') && keys.has('site')) return 'sharepoint.sites.followed';
  if (keys.has('root') && keys.has('site')) return 'sharepoint.sites.root';
  if (keys.has('locale')) return 'sharepoint.sites.locale';
  if (/\b(libraries|bibliotecas)\b/.test(text) && !column && !keys.has('item')) return 'sharepoint.lists.list';
  if (/\b(progress|operations?|operaciones|progreso)\b|進捗|操作状況/.test(text)) return list ? 'sharepoint.lists.progress' : 'sharepoint.sites.progress';
  if (keys.has('page') || /\b(news|noticias)\b|ニュース/.test(text)) {
    if (/\b(?:web ?parts|elementos web)\b|webパーツ.*(?:並べ|一覧|すべて)|どんなwebパーツ/.test(text)) return 'sharepoint.pages.parts';
    if (column && keys.has('section')) return specific && !/\b(widths|columns|columnas)\b/.test(text) ? 'sharepoint.pages.column' : 'sharepoint.pages.columns';
    if (keys.has('section')) {
      if (/\b(vertical|side)\b|縦|垂直/.test(text)) return 'sharepoint.pages.verticalSection';
      return specific && !/\b(sections|secciones)\b/.test(text) ? 'sharepoint.pages.section' : 'sharepoint.pages.sections';
    }
    if (keys.has('template')) return specific && !/\b(templates|plantillas)\b|一覧|どんな|利用できる/.test(text) ? 'sharepoint.pages.template' : 'sharepoint.pages.templates';
    if (keys.has('link')) return specific && !/\b(links|enlaces|vinculos)\b|一覧/.test(text) ? 'sharepoint.pages.newsLink' : 'sharepoint.pages.newsLinks';
    if (keys.has('comment') || /\b(news|articles?|promotion|noticias|articulos?)\b|ニュース|記事/.test(text))
      return specific && !/\b(pages|paginas|posts)\b/.test(text) ? 'sharepoint.pages.article' : 'sharepoint.pages.articles';
    if (specific && !/\b(pages|paginas)\b/.test(text)) return 'sharepoint.pages.get';
    return 'sharepoint.pages.list';
  }
  if (keys.has('version') || /\b(snapshots?|instantaneas?)\b|スナップショット/.test(text)) {
    const single = specific && !keys.has('history') && !/\b(each version|every version|cada version|versions|snapshots|versiones)\b|各バージョン|(?:バージョン|版)(?:一覧|ごと|履歴)/.test(text);
    if (/\b(document sets?|conjuntos? de documentos)\b|ドキュメントセット/.test(text)) return single ? 'sharepoint.versions.set' : 'sharepoint.versions.sets';
    if (keys.has('item')) return single ? 'sharepoint.versions.get' : 'sharepoint.versions.list';
    return;
  }
  // Item values and linked files are distinct from column definitions.
  if (keys.has('item') && !keys.has('page')) {
    if (/\b(?:title|titulo)\b|タイトル/.test(text)) return 'sharepoint.items.title';
    if (/\b(?:file|archivo|fichero)\b|ファイル/.test(text)) return 'sharepoint.items.file';
  }
  const type = /\b(content types?|tipos? de contenido)\b|コンテンツタイプ/.test(text);
  const selectedParent = childCollection(text, /サイト|リスト|ライブラリ/, /コンテンツタイプ|列|項目|フィールド/);
  if (column) {
    const single = !selectedParent && specific && !/\b(columns|fields|columnas|campos|column names|field names|nombres de columna)\b|一覧|列名/.test(text);
    const siteColumn = /\b(?:site columns?|columnas? de sitio)\b|サイト列/.test(text);
    const scope = (list && !siteColumn ? 'list' : 'site') + (type ? 'Type' : '');
    return 'sharepoint.columns.' + scope + (single ? 'Column' : '');
  }
  if (type) return 'sharepoint.types.' + (list ? 'list' : 'site') + (!selectedParent && specific && !/\b(types|tipos)\b/.test(text) ? 'Type' : '');
  if (keys.has('item')) return !selectedParent && specific && !/\b(items|rows|elementos|filas)\b/.test(text) ? 'sharepoint.items.get' : 'sharepoint.items.list';
  if (list && /\b(?:entries|records|entradas|registros)\b|リスト(?:の|内の)項目/.test(text)) return 'sharepoint.items.list';
  if (keys.has('site') && keys.has('search') && !list) return 'sharepoint.sites.search';
  if (list) return specific && !/\b(lists|libraries|listas|bibliotecas)\b|リスト(?:名|とライブラリ)?(?:の|を)?一覧/.test(text) ? 'sharepoint.lists.get' : 'sharepoint.lists.list';
}

function meeting(text: string, keys: Keys) {
  // Meeting capabilities are properties of the meeting, distinct
  // from a recording or transcript that has already been produced.
  // Discovery points to the ID-based lookup. The contract still
  // requires a numeric join ID and never accepts a URL in its place.
  if (keys.has('search') && /\b(?:join (?:link|url)|enlace para unirse)\b|参加リンク/.test(text))
    return 'meetings.online.find';
  if (/\b(?:join|meeting|access) (?:code|id|number)\b|\b(?:codigo|numero|id) (?:de acceso|numerico|de (?:la )?reunion)\b|参加(?:番号|コード)|会議\s*(?:id|コード)/.test(text)) return 'meetings.online.find';
  if (keys.has('recording') && /\b(?:automatic recording|grabacion automatica|record automatically)\b|自動録画/u.test(text) &&
      /\b(?:enabled|turned on|turned off|disabled|activad[oa]|desactivad[oa])\b|有効|無効/u.test(text)) return 'meetings.online.get';
  if (/\b(?:settings?|polic(?:y|ies)|permitted|allowed|presenters?|enable|can (?:i|we) (?!read|see|view)|pueden? presentar|configuracion|permite|permitido|moderadores)\b|設定|許可|発表者|発表でき|有効/.test(text) &&
      /\b(?:online|recordings?|record|transcrib\w*|transcript\w*|en linea|graba\w*|presenters?|moderadores)\b|オンライン|録画|文字起こし|発表者/.test(text)) return 'meetings.online.get';
  const transcript = keys.has('transcript');
  const recording = keys.has('recording');
  if (transcript && recording) return;
  if (transcript || recording) {
    if (transcript && (/^(?:read|lee(?:me|nos)?) (?:the |la |esta |this )?(?:transcript|transcripcion)\b|文字起こし.*読んで/.test(text) || keys.has('speech') || keys.has('content') && !keys.has('detail') && !/\b(transcripts|transcripciones)\b|一覧/.test(text) || /\b(text|contents?|words|verbatim|said|discussed|texto|contenido|dijo|literal)\b|本文|全文|テキスト/.test(text)))
      return 'meetings.transcripts.content';
    const detail = keys.has('detail') || /\b(this|one|when|duration|esta|este|cuando)\b|この|いつ/.test(text);
    if (recording && /\b(play|watch|download|descarga|reproducir)\b|視聴|再生|ダウンロード/.test(text)) return;
    const plural = keys.has('enumerate') || /録画はある|録画がある|録画の有無/.test(text) || /\b(recordings|transcripts|grabaciones|transcripciones)\b|一覧/.test(text);
    return 'meetings.' + (transcript ? 'transcripts' : 'recordings') + (detail && !plural ? '.get' : '.list');
  }
  if (keys.has('attendance') || keys.has('records')) {
    if (keys.has('count') && !keys.has('duration')) return 'meetings.attendance.report';
    if (keys.has('duration') || /出席者|参加者/.test(text) || /\b(who|names|joined|left|arrival|departure|quienes?|nombres|entro|salio)\b|誰|氏名|入室|退出/.test(text))
      return 'meetings.attendance.records';
    if (/\b(reports|sessions|informes|sesiones)\b|一覧/.test(text)) return 'meetings.attendance.reports';
    if (keys.has('count') || keys.has('detail')) return 'meetings.attendance.report';
    if (keys.has('report')) return 'meetings.attendance.reports';
    return 'meetings.attendance.records';
  }
  if (/\b(online meeting|reunion en linea)\b|オンライン会議/.test(text) && keys.has('detail')) return 'meetings.online.get';
}

function teams(text: string, keys: Keys) {
  const member = keys.has('member') || /\b(who|participants|quien(?:es)?|participantes)\b|誰|参加者/.test(text);
  if (keys.has('channel') && keys.has('chat')) return;
  if (keys.has('worksheet') && (keys.has('chat') || keys.has('channel')))
    return keys.has('chat') ? 'teams.chatTabs' : 'teams.channelTabs';
  if (keys.has('chat')) {
    if (/\b(?:last read|read position|ultima lectura|hasta cuando he leido)\b|既読位置|最後に読/.test(text)) return 'teams.myChat';
    if (/\b(?:visibility|hidden|visible|visibilidad|ocult[oa]s?)\b|非表示|表示状態/.test(text))
      return keys.has('enumerate') || /\bchats\b|チャット一覧/.test(text) ? 'teams.chatViews' : 'teams.chat';
    if (keys.has('favorites') && keys.has('message')) return 'teams.pinnedMessages';
    if ((keys.has('post') || keys.has('reply')) && !keys.has('message')) return;
    if (keys.has('selectedObject') || keys.has('attachment')) return 'teams.chatMessage';
    if (keys.has('message') && !/\b(?:when|timestamp|cuando|fecha)\b|送信日時|送信時刻/.test(text) &&
        /\b(?:this|that|selected|este|ese|seleccionado) (?:teams )?(?:chat )?(?:message|mensaje)\b|(?:この|その|選択した)(?:teamsの?)?(?:チャット)?メッセージ/.test(text) &&
        !/\b(?:messages|mensajes)\b|一覧/.test(text)) return 'teams.chatMessage';
    if (keys.has('message') || /\b(sent|enviados)\b|送信日時/.test(text)) return 'teams.chatMessages';
    return member || /\b(?:people|persons?|personas?)\b|参加している人|参加中の人/.test(text) ? 'teams.chatMembers' : 'teams.chats';
  }
  if (keys.has('channel') || keys.has('post')) {
    const excluded = /\b(?:except|excluding|without|omit|skip|excepto|sin contar|sin incluir|excluye)\b.{0,32}\b(?:replies|responses|respuestas)\b|返信(?:は|を)?(?:除|含めず|抜き)/u.test(text);
    if (keys.has('reply') && !excluded) return 'teams.replies';
    if (keys.has('post') || keys.has('message')) return 'teams.posts';
    if (member || keys.has('all')) return keys.has('all') || /\b(all|todos|including)\b|全員|すべて/.test(text) ? 'teams.allChannelMembers' : 'teams.channelMembers';
    if (keys.has('primary')) return 'teams.primaryChannel';
    if (keys.has('incoming') || keys.has('shared')) return 'teams.incomingChannels';
    return 'teams.channels';
  }
  if (/\b(?:tags?|etiquetas?)\b|タグ/.test(text)) {
    if (/\b(?:members|miembros|people assigned)\b|メンバー/.test(text) && !keys.has('count')) return 'teams.tagMembers';
    return keys.has('enumerate') || /\b(?:tags|etiquetas)\b|タグごと|タグ一覧/.test(text) ? 'teams.tags' : 'teams.tag';
  }
  if (keys.has('presence') && !member && !keys.has('history')) return 'teams.presence';
  if (keys.has('joined')) return 'teams.joined';
  if (member) return 'teams.members';
}

function people(text: string, keys: Keys) {
  const contact = keys.has('contact');
  const folder = keys.has('folder');
  if (keys.has('manager') && (keys.has('meetings') || keys.has('view') || keys.has('count') ||
    /\b(reports? to (?:my|the)|reportan a mi)\b|上司の部下/.test(text))) return;
  if (keys.has('colleague') && (keys.has('manager') || keys.has('direct')))
    return keys.has('manager') ? 'people.colleague.manager' : 'people.colleague.directReports';
  if (/\b(?:education|studies|estudios|formacion academica)\b|学歴/.test(text) &&
      (keys.has('colleague') || /\b(?:employee|emplead[oa])\b|社員/.test(text))) return 'people.colleague.education';
  if (keys.has('colleague') && keys.has('skills')) return 'people.colleague.skills';
  if (keys.has('colleague') && keys.has('languages')) return 'people.colleague.languages';
  if (keys.has('direct')) return 'people.reporting.directReports';
  if (keys.has('manager')) return 'people.reporting.manager';
  if (!contact && keys.has('lookup') && /@|\b(e-?mail|address|correo|direccion)\b|メール|アドレス/.test(text)) return 'people.directory.lookup';
  if (keys.has('suggestions')) return 'people.suggestions.list';
  if (keys.has('distribution')) return keys.has('detail') ? 'people.lists.get' : 'people.lists.list';
  if (keys.has('photo')) {
    if (contact) return 'people.contacts.' + (folder ? (keys.has('sizes') ? 'folderPhoto' : 'folderImage') :
      keys.has('sizes') ? 'photo' : 'image');
    if (!/\b(my|mi|mis|profile|perfil)\b|自分|私の|プロフィール/.test(text)) return;
    if (/\b(sizes|available|resolutions|disponibles|tamanos)\b|一覧|利用可能|利用できる|選べるサイズ/.test(text)) return 'people.profile.sizes';
    return keys.has('sizes') ? 'people.profile.photo' : 'people.profile.image';
  }
  if (contact && keys.has('shared')) {
    if (keys.has('detail') || /\b(?:this contact|este contacto)\b|この連絡先/.test(text)) return 'people.shared.contact';
    if (folder && !/\b(?:people|names|companies|nombres|empresas|list|lista)\b|一覧|氏名|会社名|登録/.test(text)) return 'people.shared.folder';
    return 'people.shared.contacts';
  }
  if (contact) {
    if (folder && keys.has('child')) return 'people.contacts.childFolders';
    if (folder && /\b(?:carpetas? (?:de |(?:que \w+ )?para (?:los )?)contactos|contact folders?)\b/.test(text) && !/\b(?:contacts? in|contactos? en)\b/.test(text.replace(/\b(?:contacts? folders?|carpetas? de contactos)\b/g, '')))
      return keys.has('detail') ? 'people.contacts.folder' : 'people.contacts.folders';
    const inFolder = /\b(contacts? (?:are |saved |stored ){0,2}(?:in|inside|from)|contactos? (?:tengo |guardados |hay ){0,2}(?:de|en))\b|フォルダー?(?:内|の|に).*(?:連絡先|人|誰|メンバー)/.test(text);
    if (folder && !inFolder && !keys.has('container')) return keys.has('detail') ? 'people.contacts.folder' : 'people.contacts.folders';
    if (keys.has('detail') || /\b(?:contact card|ficha de contacto)\b/.test(text) || /\b(this|that|selected|este|ese|seleccionado) (?:personal )?(?:contact|contacto)\b|(?:この|選んだ|選択した)連絡先/.test(text) || /\b(phone|mobile|number|job title|telefono|movil|cargo|direccion)\b|電話|携帯|役職/.test(text))
      return folder ? 'people.contacts.folderContact' : 'people.contacts.get';
    return folder ? 'people.contacts.inFolder' : 'people.contacts.list';
  }
  if (/\b(?:certifications?|certificates?|certificaciones?|certificados?)\b|資格|認定証/.test(text)) {
    if (keys.has('colleague')) return 'people.colleague.certifications';
    if (keys.has('profile') && !keys.has('detail')) return 'people.profile.certifications';
  }
  if (keys.has('profile')) {
    if (/\b(?:projects|proyectos)\b|プロジェクト/.test(text) && !keys.has('detail'))
      return keys.has('colleague') ? 'people.colleague.projects' : 'people.profile.projects';
    if (/\b(phones?|telephone|mobile|telefonos?|movil)\b|電話|携帯/u.test(text)) return 'people.profile.phones';
    if (keys.has('skills')) return 'people.profile.skills';
    if (/\b(jobs?|positions?|employment|puestos?|empleos?|experiencia)\b|職歴|役職/u.test(text)) return 'people.profile.positions';
    if (/\b(e-?mails?|correos?)\b|メールアドレス/u.test(text)) return 'people.profile.emails';
  }
  if (keys.has('profile') && keys.has('languages')) return 'people.profile.languages';
  if (keys.has('skills')) return 'people.profile.skills';
}

function calendar(text: string, keys: Keys) {
  // A plural set of recurring events included in a period is distinct
  // from the occurrences of one identified series.
  const inclusive = /\b(?:recurring (?:events|appointments|meetings)|(?:citas|reuniones|eventos) (?:periodic[ao]s|repetid[oa]s|recurrentes))\b/.test(text) ||
    /\b(?:include[ds]?|including|along with|all|inclu\w*|tambien|todos|todas|con las|con los)\b|込み|含め|含む|すべて|全て/.test(text);
  if (keys.has('shared')) {
    if (!keys.has('calendar') || keys.has('schedule')) return;
    if (keys.has('primary') && !keys.has('view') && !keys.has('instances')) return 'calendar.shared.primary';
    if (keys.has('instances') && !(keys.has('view') && inclusive)) return 'calendar.shared.instances';
    if (keys.has('view')) return 'calendar.shared.view';
    if (keys.has('event') && /\b(?:list|enumera|shared by|comparte)\b|一覧/.test(text)) return 'calendar.shared.events';
    return keys.has('event') ? undefined : 'calendar.shared.calendars';
  }
  if (keys.has('group') && keys.has('event') && !keys.has('attachment')) return 'calendar.groups.events';
  if (keys.has('calendar') && !keys.has('event') && /\b(?:calendars|calendarios)\b|一覧|全部|すべて|予定表[はが]いくつ/.test(text) && !keys.has('reminder') && !keys.has('group')) return 'calendar.personal.calendars';
  if (keys.has('reminder') && keys.has('calendar') && (!keys.has('event') || keys.has('view')) &&
      !keys.has('named') && !keys.has('group')) return 'calendar.personal.reminders';
  if (keys.has('attachment')) {
    if (keys.has('group')) return 'calendar.groups.attachments';
    return keys.has('named') ? 'calendar.personal.namedAttachments' : 'calendar.personal.attachments';
  }
  if (keys.has('remote') && keys.has('hours')) return 'calendar.work.recurrences';
  if (keys.has('schedule') && !keys.has('event') &&
    (keys.has('calendar') || keys.has('view') || /\b(availability|slots?|room|schedule|disponibilidad|sala|huecos?)\b|空き時間|空いて|都合/.test(text)))
    return 'calendar.availability.schedule';
  if (keys.has('group') && !keys.has('event')) return keys.has('detail') ? 'calendar.groups.get' : 'calendar.groups.list';
  const named = keys.has('named') || /\b(non-default|additional|adicional|secundaria)\b|既定以外/.test(text);
  // A time window including recurrences is a view. A specific series
  // within a window needs its own instance list.
  if (keys.has('instances') && keys.has('view') && inclusive)
    return named ? 'calendar.personal.namedView' : 'calendar.personal.view';
  if (keys.has('instances') && !/\b(pattern|rule|how often|patron|frecuencia)\b|繰り返し設定|頻度/.test(text))
    return named ? 'calendar.personal.namedInstances' : 'calendar.personal.instances';
  if (keys.has('view') && (!keys.has('detail') || /\b(events|eventos|appointments|citas)\b|一覧/.test(text))) return named ? 'calendar.personal.namedView' : 'calendar.personal.view';
  if (keys.has('event') || keys.has('instances')) {
    if (!keys.has('calendar') && /\b(invite|invitation|invitacion)\b/.test(text) &&
      !/\b(response|rsvp|respuesta|reminder)\b/.test(text)) return;
    if (keys.has('detail') || keys.has('instances') || /\b(response|rsvp|respuesta|recordatorio|reminder)\b|出欠|アラーム/.test(text))
      return named ? 'calendar.personal.namedEvent' : 'calendar.personal.event';
    return named ? 'calendar.personal.namedEvents' : 'calendar.personal.events';
  }
  if (named) return keys.has('detail') ? 'calendar.personal.calendar' : 'calendar.personal.calendars';
  if (keys.has('primary') || /\b(default|predeterminad[ao])\b|既定/.test(text)) return 'calendar.personal.default';
}

function mail(text: string, keys: Keys) {
  const across = /\b(?:all folders|mailbox|todas las carpetas|buzon)\b|全フォルダ|メールボックス/.test(text);
  const folder = keys.has('folder') && !across;
  if (across && keys.has('search')) return 'mail.search';
  if (across && keys.has('enumerate') && !keys.has('rule')) return 'mail.list';
  const single = keys.has('detail') || /\b(this|that|one|este|esta)\b|この|その/.test(text);
  if (keys.has('automatic') && (keys.has('reply') || /\b(out[ -]of[ -]office|vacation|ausencia|vacaciones)\b|不在|自動応答/.test(text)))
    return 'mail.settings.replies';
  if (keys.has('hours') && /\b(working|workday|business|laboral|laborales|trabajo)\b|勤務|稼働|就業|始業|終業/.test(text)) return 'mail.settings.hours';
  if (keys.has('locale') || /\b(date format|formato de fecha)\b|日付形式/.test(text)) return 'mail.settings.locale';
  if (/\b(focused|prioritarios|prioritaria)\b|優先受信/.test(text)) return 'mail.focused.overrides';
  if (keys.has('rule') && (keys.has('enumerate') || /\b(?:rules|reglas)\b/.test(text))) return 'mail.rules.list';
  if (keys.has('rule')) return single || /\b(errors?|restrictions|enabled|disabled|habilitada|desactivada|errores)\b|エラー|有効|無効/.test(text)
    ? 'mail.rules.get' : 'mail.rules.list';
  if (keys.has('note')) {
    if (keys.has('attachment')) return 'mail.notes.attachments';
    return single ? 'mail.notes.get' : 'mail.notes.list';
  }
  if (keys.has('category') && !keys.has('message') && !keys.has('flag') && !folder)
    return single || /\b(colou?r of|color de)\b|色は/.test(text) ? 'mail.categories.get' : 'mail.categories.list';
  if (keys.has('attachment') && !folder &&
      /\b(last modified|last change|modified date|this attachment|modificacion|este adjunto)\b|更新日時|最終更新|この添付/.test(text))
    return 'mail.attachments.get';
  if (keys.has('attachment') && !/\b(has|have|contains|tiene|hay)\b|有無|あるか/.test(text))
    return folder ? 'mail.attachments.inFolder' : 'mail.attachments.list';
  if (folder) {
    if (/\b(operations?|progress|operacion|operaciones|progreso)\b|処理状況|進捗|操作/.test(text))
      return /\b(this|that|selected|specific|esta|esa|una)\s+(?:folder )?(?:operation|operacion)\b|(?:この|その|選択した)操作/.test(text)
        ? 'mail.folders.operation' : 'mail.folders.operations';
    if (keys.has('enumerate') && keys.has('draft') || /\b(subjects|subject lines|asuntos)\b|件名/.test(text)) return 'mail.folders.messages';
    if (keys.has('count') || keys.has('detail') && !keys.has('message')) return 'mail.folders.get';
    if (keys.has('message') && (keys.has('draft') || keys.has('status') || keys.has('category')))
      return single ? 'mail.folders.message' : 'mail.folders.messages';
    if (keys.has('child')) return 'mail.children';
    if (keys.has('message') || keys.has('mail') && keys.has('container')) return 'mail.folderMessages';
    return;
  }
  if (keys.has('flag')) return 'mail.messages.targets';
  if (keys.has('subscription') || keys.has('draft') && (single || keys.has('status') || /\b(still|sigue|es|si|whether)\b|かどうか/.test(text)) || keys.has('message') && (keys.has('status') || keys.has('attachment')))
    return 'mail.messages.status';
  if (keys.has('category')) return 'mail.messages.targets';
  if (keys.has('thread')) return 'mail.thread';
  if (keys.has('unread') || /\bpor leer\b/.test(text) || /\b(?:haven['’]t|have not|not yet|never) (?:i |been )?(?:read|opened)\b/.test(text)) return 'mail.unread';
  if (/\b(search|lookup|find|matching|containing|mentions?|mentioning|se habla de|hablan de|busca\w*|rastrea\w*|localiza\w*|encuentra|contienen|mencionan)\b|検索|探して|を含む/u.test(text)) return 'mail.search';
  if (single || /\b(body|contents?|text|cuerpo|contenido|texto)\b|本文|文面/.test(text)) return 'mail.get';
  if (/\b(latest|recent|recentes|recientes|ultimos|newest|emails|messages|correos|mensajes)\b|一覧|最新|最近/.test(text)) return 'mail.list';
}

// Workbook selectors issued by the file-list flow are not interchangeable
// with a worksheet/table selected under another drive or lookup contract.
function listedWorkbook(text: string, keys: Keys) {
  if (!keys.has('excel') && !keys.has('xlsx')) return;
  text = maskValues(text);
  if (!/\b(?:file list(?:ing)?|listed (?:excel )?workbook|lista(?:do)? de (?:archivos|ficheros))\b|ファイル一覧/u.test(text)) return;
  if (keys.has('exactRoot') || keys.has('shared') || keys.has('sharepoint') ||
      /\b(?:by name|por nombre|font|fill|borders?|charts?|fuente|relleno|bordes?|graficos?)\b|名前で|フォント|罫線|グラフ/u.test(text)) return null;
  const table = keys.has('table') || /表(?:内)?の(?:セル|範囲|[a-z]{1,3}[1-9])/u.test(text);
  // The file-list flow binds addresses to a selected worksheet only.
  // A table reference is never an alternative owner for those cells.
  // A lone identifier such as a quarter or fiscal year may name a
  // workbook or sheet. Require a rectangle or explicit cell vocabulary.
  const address = text.match(/\b[a-z]{1,3}[1-9]\d{0,6}:[a-z]{1,3}[1-9]\d{0,6}\b/gu);
  if (address && (address.length !== 1 || !a1.safeParse(address[0]!.toUpperCase()).success)) return null;
  if (address || /\b(?:cells?|ranges?|celdas?|rangos?)\b|セル|範囲/u.test(text))
    return table ? null : 'excel.drive.range';
  if (table === keys.has('worksheet')) return null;
  const singular = /\b(?:(?:this|that|selected|este|esta|esa|ese) (?:sheet|worksheet|table|hoja|tabla)|details?|detalles?)\b|(?:この|その|指定した)(?:ワーク)?(?:シート|テーブル)|詳細/u.test(text);
  return 'excel.drive.' + (table ? 'table' : 'worksheet') + (singular ? '' : 's');
}

// A conflict is a terminal read decision, distinct from a request without
// an entity preference. Resolve it before any grant or schema tie-break.
const incompatibleTargets = [
  ['chat', 'channel'], ['recording', 'transcript'], ['webinar', 'townhall'],
  ['todo', 'planner'], ['onenote', 'sharepoint'],
] as const;

export function readDecision(text: string, keys: Keys) {
  if (incompatibleTargets.some(([left, right]) => keys.has(left) && keys.has(right)))
    return { kind: 'ambiguous' } as const;
  if (keys.has('recording') && /\b(?:play(?:back)?|watch|stream|download\w*|descarga\w*|reproduc\w*)\b|視聴|再生|ダウンロード/u.test(text))
    return { kind: 'unsupported' } as const;
  // Role collections list events organized by the signed-in user.
  // They do not project the identity of an arbitrary event's organizer.
  if ((keys.has('webinar') || keys.has('townhall')) &&
      /\b(?:who|qui[eé]n)\b.*\b(?:organi[sz]\w*|hosts?)\b|(?:開催者|主催者).*誰|誰.*(?:開催|主催)/u.test(text))
    return { kind: 'ambiguous' } as const;
  const workbook = listedWorkbook(text, keys);
  if (workbook === null) return { kind: 'unsupported' } as const;
  if (workbook) return { kind: 'rank', scope: 'excel.drive.', library: undefined, preferred: workbook } as const;
  const library = libraryIntent(text);
  if (library === null) return { kind: 'ambiguous' } as const;
  return { kind: 'rank', scope: readScope(keys), library, preferred: library ?? readIntent(text, keys) } as const;
}

// A scope is a constraint on every result, including runners-up. Never
// substitute personal data for a shared resource or change task providers.
function readScope(keys: Keys): string | undefined {
  if (keys.has('exactRoot')) return 'files.drive.root.byName.';
  if (keys.has('contact') && keys.has('shared')) return 'people.shared.';
  if (keys.has('delegatedInbox')) return 'mail.shared.';
  if (keys.has('calendar') && keys.has('shared')) return 'calendar.shared.';
  if (keys.has('calendar') && keys.has('group') && !keys.has('room')) return 'calendar.groups.';
  if (keys.has('webinar')) return 'meetings.webinars.';
  if (keys.has('townhall')) return 'meetings.townhalls.';
  if (keys.has('colleague') && (keys.has('manager') || keys.has('direct') || keys.has('skills') || keys.has('languages'))) return 'people.colleague.';
  if (keys.has('calendar') && keys.has('named')) return 'calendar.personal.named';
  if ((keys.has('onenote') || keys.has('notebook')) && keys.has('shared')) return 'onenote.shared';
  if (keys.has('todo') !== keys.has('planner')) return keys.has('todo') ? 'tasks.todo.' : 'tasks.planner.';
}

function delegatedInbox(text: string, keys: Keys) {
  if (keys.has('lookup') || /\b(address|member|miembro|direccion)\b|メンバー|アドレス/.test(text)) return 'mail.shared.lookup';
  if (keys.has('count')) return 'mail.shared.inbox';
  if (keys.has('message') && (keys.has('detail') || keys.has('draft') || keys.has('attachment') ||
      /\b(this|that|este|ese|selected|seleccionado)\b|このメッセージ/.test(text))) return 'mail.shared.message';
  if (keys.has('recent') || /\b(?:arrived|come in(?:to)?|came in|lately|llegad[oa]s?|llegaron)\b|届い|受信した/.test(text))
    return 'mail.shared.messages';
  if (keys.has('message') || /\b(subjects?|asuntos?|list|messages|mensajes|emails)\b|件名|一覧/.test(text))
    return 'mail.shared.messages';
  return 'mail.shared.inbox';
}

export function readIntent(text: string, keys: Keys): string | undefined {
  // Preserve Japanese voicing when folding accented Latin words.
  const q = text.replace(/\p{Script=Latin}+/gu, part => part.normalize('NFD').replace(/\p{M}/gu, ''));
  const has = (key: string) => keys.has(key);
  // Don't turn requests to change state into hints for an adjacent read.
  // The caller also applies its command gate before considering a hint.
  if (/^(?:please |por favor )?(?:send|create|invite|post|reply|forward|cancel|delete|remove|move|rename|edit|update|mark|crear?|enviar?|borrar?|eliminar?|cancelar?|mover|renombrar|actualizar?)\b|(?:作成|削除|変更|送信|追加|返信)して/.test(q)) return;
  // File values saved to disk and live ranges use different producers.
  if (has('files') && (has('excel') || has('xlsx')) && !has('worksheet') && !has('table') && !has('range') &&
      !has('shared') && !has('sharepoint') && !has('mail') && !has('attachment') &&
      /\b(?:saved|stored|guardad[oa]s?|almacenad[oa]s?)\b|保存/.test(q) && /\b(?:values?|valores?)\b|値/.test(q) &&
      !/\b(?:recalculate|recalcular)\b|再計算(?!せず|しない)/.test(q)) return 'files.document.xlsx';
  if (/\b(recalculate|recalcular)\b|再計算/.test(q)) return;
  const address = /\b[a-z]{1,3}[1-9]\d{0,6}\b/.test(q);
  if (!address && /\bformulas?\b|数式/.test(q)) return;
  if (has('calendarCollection')) return 'calendar.personal.calendars';
  if (has('mailQuery')) return 'mail.search';
  if (has('exactRoot')) return 'files.drive.root.byName.get';
  if (has('category') && has('mail') && !has('detail') &&
      /\b(?:what categories|que categorias)\b|どんな分類/u.test(q)) return 'mail.categories.list';
  if (has('room') && !has('schedule') && (!has('event') || /meeting rooms?\b/.test(q))) {
    if (/\b(workspaces?|espacios? de trabajo)\b|作業スペース|ワークスペース|作業場所/.test(q)) return 'calendar.places.workspaces';
    if (/\b(room lists?|listas? de salas)\b|会議室(?:リスト|一覧のグループ|グループ)/.test(q)) return 'calendar.places.roomLists';
    return 'calendar.places.rooms';
  }
  if (has('webinar') || has('townhall')) {
    const prefix = has('webinar') ? 'meetings.webinars.' : 'meetings.townhalls.';
    if (/\b(?:registration|register(?:ing|ed)?|sign(?:ing|ed)?[ -]?up|enrolment|inscrib(?:ir|irse|o|en)|inscripci(?:on|ones)|registro)\b|登録|申し込み/.test(q)) {
      if (/\b(?:questions?|fields?|preguntas?|campos?)\b|質問|設問/.test(q)) return prefix + 'registrationQuestions';
      return prefix + 'registrationSettings';
    }
    if (/\b(?:i (?:organi[sz]e|host)|am i (?:organi[sz]ing|hosting)|organizo yo|i am (?:the )?organi[sz]er|(?:i am|am i) (?:listed |shown )?as (?:the )?(?:main |primary )?organi[sz]er|(?:figuro|aparezco) como organizadora?|que organizo|soy (?:el |la )?organizadora?)\b|(?:自分|私)が(?:開催|主催)/.test(q))
      return prefix + 'organizer';
    if (/\b(?:co[ -]?organi[sz]ers?|coorganizador(?:a|es|as)?)\b|共同(?:開催|主催)/.test(q)) return prefix + 'coOrganizer';
    if (/\b(?:quienes? (?:van? a )?presentar|who (?:will present|is presenting))\b|発表するのは誰/u.test(q)) return prefix + 'presenters';
    if (has('attendance')) {
      if (has('records') || has('duration')) return prefix + 'attendanceRecords';
      if (has('report')) return prefix + (has('detail') && !/\b(reports|informes)\b|一覧/.test(q) ? 'attendanceReport' : 'attendanceReports');
    }
    if (/\b(presenters?|speakers?|to speak|presenting|presentadores?|ponentes?)\b|登壇|発表者|講演者/.test(q)) return prefix + 'presenters';
    if (!has('attendance') && /\b(sessions?|sesion(?:es)?)\b|セッション/.test(q))
      return prefix + (has('detail') && !/\b(sessions|sesiones)\b|一覧/.test(q) ? 'session' : 'sessions');
  }
  if (has('files') && (has('excel') || has('xlsx')) && /\b(?:plain text|texto plano|xlsx)\b|プレーンテキスト/.test(q) && !has('worksheet') && !has('table'))
    return 'files.document.xlsx';
  if (has('excel')) {
    if (has('worksheet') && /\b(?:data|datos)\b|データ/u.test(q) &&
        /\b(?:how far|hasta que|extent)\b|何(?:行|列)目まで/u.test(q)) return 'excel.worksheet.usedRange.get';
    if (has('table') && /\b(?:sort(?:ed|ing)?|ordenacion|ordenad[oa])\b|並べ替え/u.test(q)) return 'excel.table.sort.get';
    if (/\b(?:used range|rango (?:usado|utilizado|ocupado|ocupa)|parte utilizada)\b|使用(?:済み|中|されている)?(?:の)?範囲/.test(q)) return 'excel.worksheet.usedRange.get';
    // Bind the requested names to their parent even if the corresponding
    // right is absent. Worksheet titles and named ranges are distinct.
    if (has('worksheet') && has('name') && !has('range') &&
        /\b(?:sheets|worksheets|tabs|hojas|pestanas)\b|ブック.*シートの名前/u.test(q)) return 'excel.worksheets.list';
    if (/\b(named ranges?|defined names?|names? (?:[a-z]+ ){0,3}defined|nombres? (?:[a-z]+ ){0,3}definidos?|rangos con nombre)\b|名前付き範囲|定義名|定義(?:された|してある|済みの?)名前/.test(q)) return 'excel.names.list';
    if (/\b(?:borders|bordes)\b|罫線/.test(q) && !has('detail')) return 'excel.range.borders.list';
    if (/\b(fill|background|relleno|fondo)\b|塗りつぶし|背景色/.test(q)) return 'excel.range.fill.get';
    if (has('worksheet') && /\b(?:protection|protected|proteccion|protegid[ao])\b|保護/.test(q)) return 'excel.worksheet.protection.get';
    if (/\b(fonts?|typeface|fuentes?|tipografia)\b|フォント|書体/.test(q)) return 'excel.range.font.get';
    if (address && /\b(?:values?|formulas?|valores?|cells?|celdas?)\b|数式|値|セル/.test(q) &&
        !/\b(?:borders?|fill|format|bordes?|relleno|formato)\b|罫線|塗り|書式/.test(q)) return 'excel.worksheet.range.get';
    if (/\b(?:pivot tables?|tablas? dinamicas?)\b|ピボットテーブル/.test(q)) return 'excel.worksheet.pivotTables.list';
    if (/\b(?:charts?|graphs?|graficos?)\b|グラフ/.test(q)) return 'excel.worksheet.charts.list';
    if (has('table')) {
      // The table collection projects visibility flags, not row values.
      if (has('worksheet') && has('enumerate') && /\b(?:shows?|displays?|visible|muestran?|visibles)\b|表示/.test(q) &&
          /\b(?:totals? row|headers?|fila de totales|encabezados?)\b|集計行|合計行|見出し/.test(q))
        return 'excel.worksheet.tables.list';
      if (/\b(?:totals? row|fila de totales)\b|集計行|合計行/.test(q)) return 'excel.table.totalRowRange.get';
      if (has('header')) return 'excel.table.headerRowRange.get';
      if (has('column')) return 'excel.table.columns.list';
      if (/\b(rows?|filas?)\b|行/.test(q) && !/\b(header|encabezado)\b|見出し/.test(q)) return 'excel.table.rows.list';
      if (!has('range')) return has('worksheet') ? 'excel.worksheet.tables.list' : 'excel.tables.list';
    }
    if (has('worksheet') && !has('name') && !has('range') && !/\b(?:cells?|[a-z]{1,3}\d+|celdas?|rango|protection|proteccion|protected|protegida)\b|セル|保護/.test(q)) {
      const collection = /\b(worksheets|sheets|tabs|hojas|pestanas|workbook|libro)\b|一覧|ブック/.test(q);
      return has('detail') && !collection ? 'excel.worksheet.get' : 'excel.worksheets.list';
    }
  }
  if (has('excel') && !(has('xlsx') && /\b(saved|stored|guardado|guardados)\b|保存済/.test(q))) return;
  if ([has('onenote'), has('sharepoint'), has('planner') || has('todo')].filter(Boolean).length > 1) return;
  // Role and document type identify the container more precisely than
  // unqualified nouns in its title or contents.
  if (has('channel') && has('member') && has('role')) return teams(q, keys);
  if (has('files') && has('docx') && has('content') && !has('mail') && !has('attachment')) return 'files.document.docx';
  if (has('note') && /outlook/.test(q)) return mail(q, keys);
  if (has('delegatedInbox')) return delegatedInbox(q, keys);
  if (has('onenote') || has('notebook') && !has('sharepoint') && !has('files')) return notes(q, keys);
  if (has('sharepoint')) return site(q.replace(/\b(?:except|excluding|not just|excepto|sin contar|no solo)\b.*$/u, ''), keys);
  if (has('planner') || has('todo')) return task(q, keys);
  // A calendar window or series scopes a meeting even if its title
  // contains a directory term. Keep recording and attendance queries separate.
  if (has('calendar') && (has('group') || has('instances') || has('view')) && !has('manager') &&
      !has('attendance') && !has('transcript') && !has('recording')) return calendar(q, keys);
  // A numeric meeting identifier is a lookup key. "Online" here
  // describes the meeting, not a Teams user's presence.
  if (has('meetings') && !has('calendar') && !has('chat') && !has('channel') &&
      /\b(?:online meeting|reunion en linea)\b|オンライン会議/u.test(q) &&
      /\b(?:meeting (?:id|code|number)|(?:identificador|id|codigo) de (?:la )?reunion)\b|会議\s*(?:id|番号|コード)/u.test(q))
    return 'meetings.online.find';
  if (has('teams') && has('presence') && !has('chat') && !has('channel') && !has('member')) return teams(q, keys);
  if (has('chat') && has('message') && !has('mail')) return teams(q, keys);
  // A meeting artifact is the object. Staff or company terms often
  // describe the meeting, not a person to retrieve from the directory.
  if (has('meetings') && (has('recording') || has('transcript')) && !has('attachment')) return meeting(q, keys);
  if (has('contact') || has('distribution') || has('manager') || has('direct') || has('lookup') ||
      has('suggestions') || has('profile') || has('skills')) return people(q, keys);
  if (has('meetings') && (has('attendance') || has('transcript') || has('recording') || !has('calendar') && !has('event') && !has('view')))
    return meeting(q, keys);
  if (has('teams') && (has('mail') || has('calendar')) ||
    /\b(onedrive|sharepoint|onenote)\b/.test(q) && has('message')) return;
  if (has('teams') || has('channel') || has('chat') && !has('mail') && !has('thread')) return teams(q, keys);
  if (has('calendar') || has('event') || has('schedule') || has('hours') && has('remote') || has('meetings') && has('view')) return calendar(q, keys);
  if (has('mail') || has('message') || has('automatic') || has('subscription') || has('rule')) return mail(q, keys);
  if (has('docx') && (has('files') || /\b(docx|document|documento|microsoft word)\b|ワード/.test(q))) return 'files.document.docx';
  if (has('pptx')) return 'files.document.pptx';
  if (has('xlsx') && /\b(saved|stored|guardado|guardados)\b|保存済/.test(q)) return 'files.document.xlsx';
  if (has('files') || has('drive')) {
    if (has('shared') && /\b(?:is (?:it|this file) shared|esta compartido)\b|共有されて(?:い)?る/u.test(q)) return 'files.sharing.status';
    if (!has('root') && !has('folder') && !has('version') && !has('range') &&
        /\b(?:size|how (?:big|large)|space|ocupa|pesa|tamano|espacio)\b|サイズ|容量|大きさ/.test(q))
      return 'files.drive.item.get';
    if (/\b(search|find|locate|buscar?|encuentra|localiza)\b|検索|見つけ|探して/.test(q) &&
        /\b(onedrive|files?|archivo|archivos|ficheros?)\b|ファイル/.test(q) && !has('version') && !has('detail'))
      return 'files.drive.root.search';
    if (has('version') || has('history')) return 'files.drive.item.versions.list';
    if (has('range') && /\b(txt|bytes?|text file|archivo de texto)\b|テキストファイル|バイト/.test(q)) return 'files.textRange';
    if (has('root')) return 'files.drive.root.children.list';
    if (has('folder') && (has('container') || /\b(in|en|contains?|dentro)\b|フォルダー?に/.test(q))) return 'files.drive.item.children.list';
    if (has('detail') && has('item')) return 'files.drive.item.get';
    if (has('drive') && !has('item') && !has('folder')) return 'files.drives.list';
  }
}
