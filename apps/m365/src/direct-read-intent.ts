import { maskValues } from './routing-policy.ts';

// These operations use a specific producer, account route, or projection.
// Generic terms never nominate them. The grant is checked only after the
// task has identified one read, so reducing access cannot change the target.
export const directOnly = /^(?:files\.owner\.|people\.(?:personal\.|groups\.|(?:profile|colleague)\.sizedPhoto$|colleague\.image$|contacts\.(?:folderNames?|categories|folderChanges|changes)$)|teams\.(?:members\.select|member|participantTeams|userChat(?:Members?)?|userMessages?|userHosted(?:Item)?|participantStatus|channelTags?|channelTagMembers?)$|tasks\.(?:todo\.(?:self\.|listDelta$)|planner\.(?:self\.|(?:rosterPlans|rosterDelta|byOwner|bucketsByPlan|tasksByPlan|unifiedByGroup|unifiedByPlan|planTaskDelta)$))|calendar\.(?:delta|selfDelta|self|mailbox)\.)/;

export const selfId = /\b(?:signed[ -]in (?:user(?:'s)? |profile )?id|id\.? (?:de mi perfil|del usuario) actual|identificador de mi sesion)\b|サインイン中の(?:ユーザー)?\s*id/;
const changes = /\b(?:delta|changes|changed since|track|cambios)\b|差分|変更履歴|変更を(?:期間で)?追跡|変更を確認/;
const folder = /\b(?:folders?|carpetas?)\b|フォルダ/;
const photo = /\b(?:photo|picture|profile image|foto|imagen)\b|写真|画像/;
const sizes = /\b(?:dimensions?|height|width|dimensiones|alto|ancho)\b|寸法|縦横/;
const many = /\b(?:all|each|every|todos|todas|cada)\b|一覧|すべて|複数/;
const select = /\b(?:select|pick|choose|selecciona\w*|elige|elegir)\b|選択|選ぶ/;
const details = /\b(?:one|this|selected|specific|detail\w*|este|esta|un[ao]?|detalles?|elegid[oa])\b|選択した|この|指定した|詳細/;

function schedule(q: string, self: boolean) {
  const box = /\b(?:mailbox|buzon)\b|メールボックス/.test(q);
  const event = /\b(?:events?|appointments?|eventos?|citas?)\b|予定(?!表)|イベント/.test(q);
  const calendar = /\b(?:calendars?|calendarios?)\b|予定表|カレンダー/.test(q);
  // Losing track of a collection does not request a change feed.
  const track = changes.test(q.replace(/\b(?:lost|lose|losing) track\b/gu, ''));
  if (!calendar && !(box && (event || /occurrences|repeticiones|horarios/.test(q))) || !self && !track && !box) return;
  const primary = /\b(?:default|primary|predeterminad[oa]|principal)\b|既定/.test(q);
  const other = /\b(?:other calendars?|another calendar|secondary|otros? calendarios?|secundario)\b|他の予定表|別の予定表/.test(q);
  const group = /\b(?:groups?|grupos?)\b|グループ/.test(q);
  const window = /\b(?:by date|date range|por fecha|intervalo de fechas)\b|期間|日付別/.test(q);
  if (Number(box) + Number(primary) + Number(group || other) > 1 ||
      /shared|delegate|compartid|delegad|共有|代理/.test(q)) return null;
  const owner = box ? 'mailbox' : primary ? 'default' : group ? 'grouped' : other ? 'named' : undefined;
  if (track) {
    const prefix = self ? 'calendar.selfDelta.' : 'calendar.delta.';
    if (/\b(?:calendar list|list of calendars|lista de calendarios)\b|予定表(?:の)?一覧/.test(q) && !event) return prefix + 'calendars';
    if (window) return primary ? prefix + 'view' : other && !group ? prefix + 'namedView' : null;
    if (!owner || !event && !/horario|日時/.test(q) || /attachments?|adjuntos?|添付/.test(q)) return null;
    return prefix + owner + 'Events';
  }
  if (!self && !box) return;
  if ((event || /occurrences|repeticiones/.test(q)) && owner) {
    const prefix = self ? 'calendar.self.' + owner + '.' : 'calendar.mailbox.';
    const attachments = /\b(?:attachments?|adjuntos?)\b|添付/.test(q);
    const instances = /\b(?:occurrences?|instances?|exceptions?|repeticiones|excepciones)\b|繰り返し|例外/.test(q);
    if (Number(window) + Number(attachments) + Number(instances) > 1) return null;
    if (attachments) return /content|download|contenido|descarg|本文|ダウンロード/.test(q) ? null : prefix + 'attachments';
    if (instances) return prefix + 'instances';
    if (window) {
      if (box) return null;
      if (primary && !/preview|preliminar|プレビュー/.test(q)) return 'calendar.self.view';
      return prefix + 'view';
    }
    return prefix + (many.test(q) || /\b(?:events|appointments|eventos|citas)\b/.test(q) ? 'events' : 'event');
  }
  if (!self || event || box) return null;
  if (/\b(?:calendar groups?|grupos? de calendarios)\b|予定表グループ/.test(q))
    return many.test(q) || /\b(?:groups|grupos)\b/.test(q) ? 'calendar.self.groups' : 'calendar.self.group';
  const plural = many.test(q) || /\b(?:calendars|calendarios)\b/.test(q);
  if (group) return plural ? 'calendar.self.groupCalendars' : 'calendar.self.groupCalendar';
  if (primary) return 'calendar.self.primary';
  if (other) return plural ? 'calendar.self.calendars' : 'calendar.self.calendar';
  return null;
}

function todo(q: string, self: boolean) {
  if (!/\b(?:to do|microsoft todo)\b/.test(q)) return;
  const list = /\b(?:lists?|listas?)\b|リスト/.test(q);
  const task = /\b(?:tasks?|tareas?)\b|タスク/.test(q);
  if (!self) return changes.test(q) && list && !task ? 'tasks.todo.listDelta' : undefined;
  const prefix = 'tasks.todo.self.';
  if (changes.test(q)) return task ? prefix + 'taskDelta' : list ? prefix + 'listDelta' : null;
  if (/\b(?:attachments?|adjuntos?)\b|添付/.test(q)) {
    if (/pdf|html|docx|download|descarg|ダウンロード/.test(q)) return null;
    if (/\b(?:text|texto)\b|テキスト/.test(q)) return prefix + 'attachmentText';
    return prefix + (many.test(q) || /attachments|adjuntos/.test(q) ? 'attachments' : 'attachment');
  }
  if (/\b(?:references?|referencias?)\b|参照/.test(q))
    return prefix + (many.test(q) || /references|referencias/.test(q) ? 'references' : 'reference');
  if (/\b(?:steps?|checklist|pasos?)\b|チェックリスト|ステップ/.test(q))
    return prefix + (/\b(?:step|paso)\b|ステップの/.test(q) ? 'step' : 'checklist');
  if (task) return prefix + (many.test(q) || /\b(?:tasks|tareas)\b/.test(q) ? 'tasks' : 'task');
  if (list) return prefix + (many.test(q) || /\b(?:lists|listas)\b/.test(q) ? 'lists' : 'list');
  return null;
}

function planner(q: string, self: boolean) {
  if (!/\bplanner\b/.test(q)) {
    // The planner source is not established by a generic task, team or
    // plan name. Never substitute a provider for a filtered view.
    if (/\b(?:plan|plans|planes|roster)\b|プラン|名簿/.test(q) && /\broster plans?\b|plans in a roster|planes de una lista de miembros|名簿.*プラン|by plan|por plan|プラン別|by group|por grupo|グループ別|plans owned by|planes de un equipo|チームが所有するプラン|plan task changes|changes to plan tasks|cambios en tareas del plan|プランのタスク変更/.test(q)) return null;
    return;
  }
  const prefix = 'tasks.planner.';
  const roster = /\b(?:rosters?|listas? de miembros)\b|名簿/.test(q);
  if (self) {
    const targets = [
      [roster, 'rosterPlans'], [/shared with me|compartidos conmigo|自分と共有/.test(q), 'plans'],
      [/assigned|asignad|担当/.test(q), 'assigned'], [/my day|mi dia|今日の予定/.test(q), 'myDay'],
      [/favou?rite|favorit|お気に入り/.test(q), 'favorites'], [/recent|reciente|最近/.test(q), 'recent'],
      [/activity|actividad|履歴/.test(q), 'activity'],
    ] as const;
    const hits = targets.filter(([hit]) => hit);
    return hits.length === 1 ? prefix + 'self.' + hits[0]![1] : null;
  }
  if (roster) return prefix + (changes.test(q) ? 'rosterDelta' : 'rosterPlans');
  const task = /\b(?:tasks|tareas)\b|タスク/.test(q);
  if (/unified|unificad|統合/.test(q)) {
    if (task && /\bplan\b|プラン/.test(q)) return prefix + 'unifiedByPlan';
    if (!task && /group|grupo|グループ/.test(q)) return prefix + 'unifiedByGroup';
    return;
  }
  if (/\b(?:owned by|by owner|propiedad|propietario)\b|チーム所有/.test(q) && /team|equipo|チーム/.test(q)) return prefix + 'byOwner';
  if (task && changes.test(q) && /\bplan\b|プラン/.test(q)) return prefix + 'planTaskDelta';
  if (/\b(?:by plan|filter\w* by plan|por plan)\b|プラン別/.test(q)) {
    if (/bucket|deposito|バケット/.test(q)) return prefix + 'bucketsByPlan';
    return task ? prefix + 'tasksByPlan' : null;
  }
}

function drive(q: string, self: boolean) {
  const business = /\b(?:business drives?|unidad(?:es)? empresarial(?:es)?)\b|業務用ドライブ/.test(q);
  const selected = /\b(?:checked drive|selected drive|raiz de la unidad|unidad (?:verificada|seleccionada|comprobada))\b|(?:選択した|確認した|確認済み)ドライブ/.test(q);
  const primary = /\b(?:default drive|unidad predeterminada)\b|既定のドライブ/.test(q);
  if (photo.test(q) || /\b(?:contacts?|contactos?|chat|to do|events?|eventos?|calendar|calendario)\b|連絡先|チャット|添付|予定表/.test(q)) return;
  const file = /\b(?:files?|drive|bytes|archivos?|unidad|items?|folders?|carpetas?)\b|ファイル|ドライブ|バイト|フォルダ/.test(q);
  if (!selected && !business && !primary && !(self && file)) return;
  if (/shared|sharepoint|teams|compartid|共有|redirect|download|descarga|ダウンロード|リダイレクト/.test(q) ||
      Number(selected) + Number(primary) + Number(self) > 1) return null;
  if (business && /\b(?:drives|unidades)\b|一覧/.test(q)) return 'files.owner.users.list';
  const prefix = 'files.owner.' + (primary ? 'me.' : self ? 'users.' : 'drives.');
  if (changes.test(q)) return prefix + 'delta';
  if (/versions|versiones|バージョン.*一覧/.test(q)) return primary || self ? prefix + 'versions' : null;
  if (/\bversion\b|バージョン/.test(q)) return prefix + 'version';
  if (selected || business) {
    if (/\b(?:root|raiz)\b|ルート/.test(q)) return prefix + 'root';
    if (/metadata|metadatos|概要|情報/.test(q) || business) return prefix + 'metadata';
    return null;
  }
  if (/bytes|バイト/.test(q) && /text|テキスト/.test(q)) return prefix + 'textRange';
  if (folder.test(q) && /contents|children|items|contenido|elementos|項目|内容/.test(q)) return prefix + 'children';
  if (/size|name|metadata|nombre|tamano|サイズ|ファイル名/.test(q)) return prefix + 'item';
  return null;
}

function people(q: string, self: boolean) {
  const contacts = /\b(?:contacts?|contactos?)\b|連絡先/.test(q);
  const inFolder = folder.test(q);
  if (contacts && /shared|compartid|共有/.test(q)) return self ? null : undefined;
  // A group's name may contain a photo term. Distinguish the named
  // calendar from a request for an image of the group itself.
  const object = q.replace(/\b(?:photo|picture) (?=(?:club )?group(?:['’]s)? calendar\b)|(?:写真|画像)(?=\p{Script=Han}{0,4}のグループ(?:予定表|カレンダー))/gu, '');
  if (photo.test(object) && !contacts && !self) {
    const sized = /requested size|specific size|at size|tamano (?:concreto|especifico)|指定.*サイズ|\b\d{2,3}x\d{2,3}\b/.test(q);
    const group = /groups?|grupos?|グループ/.test(q);
    const colleague = /colleague|coworker|colega|companero|同僚/.test(q);
    if (group && colleague) return null;
    if (group) {
      if (/joined|mis grupos|所属/.test(q) && /sizes|tamanos|サイズ/.test(q)) return 'people.groups.joinedSizes';
      if (sized) return 'people.groups.sizedPhoto';
      if (/sizes|tamanos|サイズ一覧/.test(q)) return 'people.groups.sizes';
      if (sizes.test(q)) return 'people.groups.photo';
      return /read|fetch|jpeg|image|imagen|obten|取得|画像/.test(q) ? 'people.groups.image' : null;
    }
    if (sized) return colleague ? 'people.colleague.sizedPhoto' :
      /\b(?:my|mi)\b|自分/.test(q) ? 'people.profile.sizedPhoto' : null;
    if (colleague && /read|fetch|jpeg|image|perfil|imagen|取得|画像/.test(q) && !sizes.test(q)) return 'people.colleague.image';
  }
  const prefix = self ? 'people.personal.' : 'people.contacts.';
  if (contacts && inFolder && changes.test(q)) {
    const inside = /contacts? (?:changes |in |within )|contactos en |フォルダ.*連絡先/.test(q);
    return prefix + (inside ? 'changes' : 'folderChanges');
  }
  const categories = /categories|categorias|分類項目/.test(q);
  if (!self) {
    if (!contacts || !inFolder) return;
    if (categories) return prefix + 'categories';
    if (/names|nombres|名.*一覧/.test(q) && /top.level|primer nivel|最上位/.test(q)) return prefix + 'folderNames';
    if (/current name|nombre actual|現在の名前/.test(q)) return prefix + 'folderName';
    return;
  }
  if (/suggested|suggestions|sugerid|sugieren|おすすめ/.test(q)) return prefix + 'suggestions';
  const modified = /modific|modified|modificaron|更新日時/.test(q);
  if (/distribution list|listas? de distribucion|配布リスト/.test(q))
    return categories ? prefix + 'list' : modified ? prefix + 'lists' : null;
  if (!contacts) return;
  const work = /work details|employer|work info|laboral|勤務先/.test(q);
  if (/subfolder|subcarpeta|サブフォルダ/.test(q))
    return prefix + (work ? 'childContact' : select.test(q) ? 'children' : 'childContacts');
  if (photo.test(q)) {
    if (!/listed|modific|lista|一覧/.test(q)) return null;
    const dims = sizes.test(q) || /サイズ|tamano/.test(q);
    return prefix + (inFolder ? dims ? 'folderPhoto' : 'folderImage' : dims ? 'photo' : 'image');
  }
  if (work) return prefix + (inFolder ? 'folderContact' : 'contact');
  if (modified) return prefix + (inFolder ? 'inFolder' : 'contacts');
  if (inFolder && /job titles|cargos|役職/.test(q)) return prefix + 'roles';
  if (inFolder && /name|nombre|名前/.test(q)) return prefix + (select.test(q) ? 'folders' : 'folder');
  return null;
}

function teams(q: string, self: boolean) {
  const channel = /\b(?:channel|canal)\b|チャネル/.test(q);
  const member = /\b(?:members?|miembros?)\b|メンバー/.test(q);
  const chat = /\bchat\b|チャット/.test(q);
  const participant = /\b(?:participants?|participantes?)\b|参加者/.test(q);
  const role = /\b(?:roles?|papel)\b|役割/.test(q);
  if (participant && /\b(?:presence|presencia)\b|プレゼンス/.test(q) &&
      /\b(?:communications|comunicaciones)\b|コミュニケーション/.test(q)) {
    // Only a participant selected from a chat can supply this reference.
    // Return a terminal miss rather than falling through to another source.
    const other = channel || /\b(?:meeting|webinar|town hall|reunion|seminario web|asamblea)\b|会議|ウェビナー|タウンホール/.test(q);
    const inChat = /\bchat participants?\b|\bparticipants? (?:in|of|from) (?:a |the |this |my )?(?:teams )?chat\b/.test(q) ||
      /\bparticipantes? (?:del|de|en) (?:un |el |este |mi )?chat\b|チャット(?:内の|の)?参加者/.test(q);
    return inChat && !other ? 'teams.participantStatus' : null;
  }
  if (channel && /\b(?:reply|replies|replying|respuesta|responde)\b|返信/.test(q)) return;
  if (channel && /\b(?:tags?|etiquetas?)\b|タグ/.test(q)) {
    if (/^(?:please |por favor )?(?:tag|mention|etiqueta|menciona) |タグ付け|メンションして/.test(q)) return null;
    if (member) return /\b(?:members|miembros)\b|一覧/.test(q) ? 'teams.channelTagMembers' : 'teams.channelTagMember';
    return /tags|etiquetas|一覧/.test(q) ? 'teams.channelTags' : 'teams.channelTag';
  }
  if (chat && participant && /participant.s teams|teams of|equipos de|所属チーム/.test(q)) return 'teams.participantTeams';
  if (chat && self) {
    if (channel) return null;
    if (/inline|hosted|insertad|埋め込み/.test(q)) return /items|elementos|一覧/.test(q) ? 'teams.userHosted' : 'teams.userHostedItem';
    if (participant) return role ? 'teams.userChatMember' : select.test(q) ? 'teams.userChatMembers' : null;
    if (/message|mensaje|メッセージ/.test(q)) return select.test(q) && !details.test(q) ? 'teams.userMessages' :
      details.test(q) ? 'teams.userMessage' : null;
    if (/type|dates|tipo|fechas|種類|日時/.test(q)) return 'teams.userChat';
    return null;
  }
  if (member && !chat && !channel && /\b(?:team|equipo)\b|チーム/.test(q)) {
    if (select.test(q)) return 'teams.members.select';
    if (role && !/\b(?:members|miembros)\b|一覧/.test(q)) return 'teams.member';
  }
}

export function directRead(text: string) {
  const q = maskValues(text).replace(/\p{Script=Latin}+/gu, s => s.normalize('NFD').replace(/\p{M}/gu, ''));
  const self = selfId.test(q) || /\b(?:my signed[ -]in account|mi cuenta actual)\b|サインイン中のアカウント/.test(q);
  const hits = [schedule, todo, planner, drive, people, teams].map(match => match(q, self)).filter(op => op !== undefined);
  if (!hits.length && !self) return;
  if (/\b(?:or|either|instead|o)\b|または|あるいは/.test(q)) return null;
  if (hits.length !== 1 || !hits[0] || !directOnly.test(hits[0])) return null;
  if (/@|\b(?:other user|another user|their|his|her|someone else|otro usuario|otra cuenta|ajena|su cuenta)\b|他のユーザー|別のアカウント|他人/.test(q)) return null;
  return hits[0];
}
