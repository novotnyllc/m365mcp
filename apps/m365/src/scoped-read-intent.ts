import { selectorOnly, selectorRead } from './selector-read-intent.ts';
import { directOnly, directRead, selfId } from './direct-read-intent.ts';
import { maskValues } from './routing-policy.ts';

// A shared noun isn't evidence for a particular reference issuer. These
// reads require an explicit location, parent, or projection in the task.
export function requiresSource(op: string) {
  return selectorOnly.test(op) || directOnly.test(op) || /^(?:onenote\.(?:me|groups|sites)\.|sharepoint\.terms\.|sharepoint\.taxonomy\.(?:branch|descendant)|files\.sharing\.|teams\.(?:associatedTeams|myChatMembers|myChannelAccess)$|tasks\.(?:todo\.attachmentText|planner\.requirements)$)/.test(op);
}

function notebook(q: string) {
  if (!/\b(?:onenote|notebooks?|blocs?)\b|ノートブック/.test(q)) return;
  // The 365 group can have a name. Exclude section groups from
  // ownership evidence before comparing the competing sources.
  const owner = q.replace(/section groups?|grupos? de secciones|セクショングループ/gu, '');
  const group = /(?:\b(?:microsoft\s*|m)365\b|365\s*(?:の|グループ))/u.test(owner) &&
    /\b(?:group|grupo)\b|グループ/u.test(owner);
  const site = /\b(?:sharepoint|site|sitio)\b|サイト|シェアポイント/.test(q);
  const shared = /\b(?:shared|compartid\w*)\b|共有/.test(q);
  const accessible = !shared && /\b(?:accessible notebooks|notebooks i can access|blocs(?: de notas)? accesibles)\b|アクセスできるノートブック/.test(q);
  const recent = /\b(?:recently (?:accessed|used|opened)|(?:used|opened|accessed) (?:most )?recently|recientes?|(?:utilizado|usado|abierto) ultimamente)\b|最近(?:開|使用|使)/.test(q);
  if (!group && !site && !accessible && !recent) return;
  if (shared || Number(group) + Number(site) + Number(accessible) > 1 ||
      /\b(?:personal|pdf|html|png|links?|enlaces?)\b|リンク/.test(q)) return null;
  const source = group ? 'onenote.groups.' : site ? 'onenote.sites.' : 'onenote.me.';
  if (/\b(?:attachments?|adjuntos?|jpeg)\b|添付/.test(q))
    return (group || site) && /\b(?:text|texto|jpeg)\b|テキスト/.test(q) ? source + 'resource' : null;
  if (/\b(?:content|text|body|says?|written|texto|contenido|pone|dice)\b|本文|テキスト|内容|書いてある|書かれ/.test(q))
    return (group || site) && /\b(?:page|pagina)\b|ページ/.test(q) ? source + 'text' : null;
  // Remove the location before interpreting a nested parent. A Microsoft
  // 365 group is not itself a OneNote section group.
  const child = q.replace(/(?:section groups?|(?:sub)?grupos? de secciones|セクション\s*グループ)/g, '#');
  const section = /\b(?:sections?|seccion(?:es)?)\b|セクション/.test(child);
  const page = /\b(?:pages?|paginas?)\b|ページ/.test(q);
  const nested = /\b(?:nested|subgroups?|child|subgrupos?|anidad\w*)\b|入れ子|下位|子グループ/.test(q);
  const many = /\b(?:notebooks|blocs|sections|secciones|groups|grupos|pages|paginas|titles|titulos)\b|一覧|すべて|全部|並べて/.test(q.replace(/\bgrupo de secciones\b/g, '#'));
  if (recent) return !group && !site && !section && !page && !child.includes('#') &&
    /\b(?:notebooks|blocs)\b|ノートブック/.test(q) ? source + 'recent' : null;
  if (source === 'onenote.me.' && (!many || nested || section && page)) return null;
  const book = !accessible && /\b(?:notebook|bloc)\b|ノートブック/.test(q);
  if (page) return source + (many ? section ? 'sectionPages' : 'pages' : 'page');
  if (/\bsecciones (?:del|de un|de este) grupo\b(?! de microsoft)/.test(q))
    return accessible ? null : source + 'groupSections';
  if (child.includes('#')) {
    if (nested || child.split('#').length > 2) return source + 'childGroups';
    if (section) return accessible ? null : source + 'groupSections';
    return source + (many ? book ? 'notebookGroups' : 'sectionGroups' : 'sectionGroup');
  }
  if (section && book && /ノートブック(?:に|内|の中|配下)(?!.*(?:この|その|選択した)セクション).*セクション/.test(q)) return source + 'notebookSections';
  if (section) return source + (many ? book ? 'notebookSections' : 'sections' : 'section');
  if (group && /グループ(?:の|内の?|にある)(?:onenote)?ノートブックを/.test(q) && !/(?:この|その|特定の|選択した)ノートブック/.test(q)) return source + 'notebooks';
  if (!accessible && /\b(?:notebooks?|blocs?)\b|ノートブック/.test(q)) return source + (many ? 'notebooks' : 'notebook');
  return null;
}

function taxonomy(q: string) {
  if (/\b(?:global set|conjunto global)\b/.test(q) && !/\b(?:terms?|terminos?)\b/.test(q)) return null;
  if (!/\b(?:terms?|terminos?|taxonomy|taxonomia|almacen general)\b|用語/.test(q)) return;
  const global = /\b(?:global(?:es)?|general|tenant[- ]wide)\b|共通|グローバル/.test(q);
  const site = /\b(?:sites?|sitios?)\b|サイト/.test(q);
  const child = /\b(?:child|children|narrower|secundarios?|hijos?|subterms?)\b|下位|子用語/.test(q);
  if (!global && !child) return;
  if (global && site || /\b(?:linked|enlazados?|vinculados?)\b|リンクされた/.test(q)) return null;
  const relation = /\b(?:relations?|relationships?|reuse\w*|pinned|pin|relacion(?:es)?|reutiliz\w*)\b|関係|再利用/.test(q);
  const set = /\b(?:sets?|conjuntos?)\b|セット/.test(q);
  if (!global) {
    if (!site && !/\b(?:sharepoint|labels?|etiquetas?)\b|ラベル/.test(q) && !relation) return;
    if (relation) return 'sharepoint.taxonomy.branchRelations';
    if (/\b(?:child term|termino (?:hijo|secundario)|labels?|etiquetas?)\b|用語の(?:ラベル|詳細|日付)/.test(q))
      return 'sharepoint.taxonomy.descendant';
    return 'sharepoint.taxonomy.branch';
  }
  const prefix = 'sharepoint.terms.';
  if (/\b(?:languages?|idiomas?)\b|言語/.test(q)) return prefix + 'languages';
  if (relation) return prefix + (set ? 'relations' : 'termRelations');
  if (child) return prefix + 'children';
  if (/\b(?:top[ -]level|root|raiz|primer nivel)\b|最上位/.test(q)) return prefix + 'terms';
  if (set) return prefix + (/\b(?:sets|conjuntos)\b|セット.*一覧/.test(q) ? 'sets' : 'set');
  if (/\b(?:groups?|grupos?)\b|グループ/.test(q)) {
    if (/\b(?:term (?:in|within)|termino (?:en|dentro))\b|グループ内の用語/.test(q)) return prefix + 'groupTerm';
    if (/\b(?:by (?:exact )?name|por nombre)\b|名前で/.test(q)) return prefix + 'groups';
    if (/\b(?:groups|grupos)\b|グループ一覧/.test(q)) return null;
    return prefix + 'group';
  }
  return /\b(?:labels?|etiquetas?|details?|detalles?)\b|ラベル|表示名|詳細/.test(q) ? prefix + 'term' : null;
}

function sharing(q: string) {
  if (!/\b(?:sharing|shared|compartid\w*)\b|共有/.test(q)) return;
  const file = /\b(?:onedrive|files?|folders?|archivos?|carpetas?)\b|ファイル|フォルダ/.test(q);
  const role = /\b(?:roles?|roles? de acceso)\b|ロール/.test(q);
  if (!file && !/\b(?:sharing indicator|compartido un elemento|sharing roles|roles de acceso compartido)\b|項目の共有状況|共有ロール/.test(q)) return;
  if (/\b(?:teams|sharepoint|outlook|mail|todo|to do|correo|onenote|calendar)\b|チーム|メール|予定表/.test(q)) return;
  if (/\b(?:who|whose|names?|links?|users?|recipients?|quien(?:es)?|nombres?|usuarios?|enlaces?)\b|誰(?!かと共有され)|リンク|名前|ユーザー/.test(q)) return null;
  // The service only returns role names. Never imply those are an
  // individual's permissions or an exhaustive list of recipients.
  if (role && /['’]s\b|@|\b(?:their|his|her|for (?!the |this |my |a )|de (?!acceso\b|uso\b|mi\b|un\b|la\b|este\b|esta\b|onedrive\b))|(?:さん|氏|人|個人|自分|私)の|に付与/.test(q)) return null;
  if (role) return 'files.sharing.roles';
  if (/\b(?:indicator|marker|status|marked|is (?:this|that)|esta compartid\w*|se ha compartido)\b|共有(?:状態|状況|されて(?:い)?る|されていますか)/.test(q)) return 'files.sharing.status';
}

export function scopedRead(text: string) {
  const q = maskValues(text).replace(/\p{Script=Latin}+/gu, part => part.normalize('NFD').replace(/\p{M}/gu, ''));
  const selected = selectorRead(q, selfId.test(q));
  if (selected !== undefined) return selected;
  const target = directRead(text);
  if (target !== undefined) return target;
  const targets = [notebook(q), taxonomy(q), sharing(q)];
  if (/\b(?:associated teams|teams associated|equipos asociados)\b|関連(?:する)?チーム/.test(q))
    targets.push('teams.associatedTeams');
  if (/\b(?:my chat list|mi lista de chats?|chat de mi lista)\b|自分のチャット一覧/.test(q) &&
      /\b(?:participants?|participates|members?|participantes?|miembros?)\b|参加者|メンバー/.test(q))
    targets.push('teams.myChatMembers');
  const channel = /\b(?:channel|canal)\b|チャネル/.test(q);
  // The teams a channel is shared with and channels shared with a team
  // use opposite reference directions.
  if (channel && /\b(?:share[ds]?|compart\w*)\b|共有/.test(q) &&
      /\b(?:which|what|other) (?:other )?teams\b(?! channel)|\b(?:que|otros) (?:otros )?equipos\b|どのチーム|共有先のチーム/.test(q)) {
    targets.push(/member|miembro|メンバー|chat|チャット/.test(q) ? null : 'teams.sharedWith');
  } else if (channel && /\b(?:access|acceso)\b|アクセス/.test(q)) {
    if (/\b(?:other|another|otro|otra|usuario|user)\b|ほかの|他の/.test(q)) targets.push(null);
    else if (/\b(?:my (?:channel )?access|can i|do i|mi acceso|tengo|puedo)\b|(?:自分|私)(?:が|の|は)/.test(q))
      targets.push('teams.myChannelAccess');
  }
  if (/\b(?:to do|microsoft todo)\b/.test(q) && /\b(?:attachments?|adjunt\w*)\b|添付/.test(q) &&
      /\b(?:text|texto)\b|テキスト/.test(q))
    targets.push(/\b(?:pdf|word|docx|html)\b/.test(q) ? null : 'tasks.todo.attachmentText');
  if (/\bplanner\b/.test(q) && /\b(?:requirements?|requisitos?)\b|完了(?:条件|要件)/.test(q))
    targets.push('tasks.planner.requirements');
  const found = targets.filter(target => target !== undefined);
  return found.length > 1 ? null : found[0];
}

// Recheck intent with only the bound noun phrases normalized. A term
// set is not an edit command, nor are labels a request to tag someone.
export function readNouns(text: string, op: string) {
  if (op.startsWith('people.colleague.') && op.endsWith('.detail')) return text
    .replace(/\blast update\b/gu, 'modification date')
    .replace(/\betiquetas de (?=mentoría|colaboración)/gu, 'categorías de ');
  if (op.startsWith('teams.channelTag')) return text
    .replace(/\b(?:mention )?tags?\b(?! (?:someone|them|him|her|me|us|everyone))/gu, 'label')
    .replace(/\betiquetas?(?= de| del)/gu, 'categorías');
  if (op.startsWith('sharepoint.')) return text
    .replace(/\b(term|global) set\b/gu, '$1 collection')
    .replace(/\betiquetas (?=de)/gu, 'nombres ');
  if (op === 'tasks.planner.requirements') return text.replace(/\brequisitos para completar\b/gu, 'requisitos de');
  return text;
}
