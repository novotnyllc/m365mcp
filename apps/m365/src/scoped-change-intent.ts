// These actions share nouns with other rights. Require a complete directive
// before considering any grant, so a missing right never changes the target.
const directives: Record<string, RegExp> = {
  'tasks.planner.moveBucket': /^(?:reorder (?:a|this|the) (?:planner bucket|bucket in planner)|reordena (?:un|el|este) (?:deposito|cubo) de planner|plannerのバケット(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveInBucket': /^(?:reorder (?:a|this|the) planner task (?:within|in) its bucket|reordena (?:la|una|esta) tarea de planner en su (?:deposito|cubo)|plannerのバケット内でタスク(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveInProgress': /^(?:reorder (?:a|this|the) planner task (?:within|in) its progress column|reordena (?:la|una|esta) tarea de planner en su columna de progreso|plannerの進捗列でタスク(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveUnassigned': /^(?:reorder (?:an|this|the) unassigned (?:planner task|task in planner)|reordena (?:la|una|esta) tarea sin asignar de planner|plannerの未割り当てタスク(?:の順番を変えて|を並べ替えて))$/u,
};

// Route by independent evidence for the transition, resource, and owner.
// A recognized transition with missing or incompatible arguments returns
// null. It must not degrade into a read or a less specific action.
const scopedIds = [
  'calendar.dismissReminder', 'calendar.snoozeReminder', 'files.xlsx.createInRoot',
  'mail.copy', 'mail.folders.categorize', 'mail.folders.flag', 'mail.rules.createCategory',
  'teams.markUnreadAfter', 'tasks.planner.checkStep',
];
export const directiveIds = Object.freeze([...Object.keys(directives), ...scopedIds]);

export function requiresDirective(id: string) {
  return directiveIds.includes(id);
}

export function scopedChange(request: string, keys: ReadonlySet<string>, acts: ReadonlySet<string>) {
  const text = request.replace(/(?:ください)?[.!。]?$/u, '').trim();
  const has = (key: string) => keys.has(key);
  const existing = Object.keys(directives).find(id => directives[id]!.test(text));
  if (existing) return existing;
  const oneOwner = !['shared', 'group', 'sharepoint', 'channel', 'attachment'].some(has);
  const mailbox = oneOwner && !['files', 'chat', 'teams', 'contact', 'calendar', 'planner', 'todo'].some(has);
  if (has('reminder') && /^(?:dismiss|snooze|descartar?|pospon(?:er)?|aplazar?)\b|(?:解除|消去|スヌーズ|延期)して$/u.test(text)) {
    if (!oneOwner || has('named') || !/\b(?:outlook|calendario|calendar)\b|カレンダー|予定表/u.test(text)) return null;
    return /^(?:dismiss|descartar?)\b|(?:解除|消去)して$/u.test(text) ? 'calendar.dismissReminder' : 'calendar.snoozeReminder';
  }
  const copy = /^(?:copy|duplicate|copiar?|duplicar?|(?:put|make|place|save) (?:a )?copy of)\b|(?:メール.*コピー|メール.*複製).*(?:して|入れて|置いて)/u.test(text);
  // A copy and a relocation have different effects on the original.
  if (!copy && /^(?:move|put|send|mueve|envia|pon)\b.*\b(?:copy|copia)\b|コピー.*(?:移動|送信)/u.test(text)) return null;
  if (copy) {
    const destination = /\b(?:to|in|into|a|en)\b[^.?!;]*\b(?:folder|carpeta)\b|フォルダー?に/u.test(text);
    return mailbox && has('mail') && has('folder') && destination && !has('rule') &&
      !/\b(?:folders|carpetas|move|delete|mueve|borra|elimina)\b|移動|削除/u.test(text) ? 'mail.copy' : null;
  }
  if (has('rule') && acts.has('create') && /\b(?:categor\w+|clasific\w+)\b|分類/u.test(text)) {
    const disabled = /\b(?:disabled|desactivad[ao]|inhabilitad[ao])\b|無効|停止中/u.test(text);
    return disabled && mailbox && /^(?:create|make|crear?)\b|ルールを(?:作って|作成して)/u.test(text) &&
      !/\b(?:enabled|activate|enable|forward|activar?|reenvi\w+)\b|有効|転送/u.test(text) ? 'mail.rules.createCategory' : null;
  }
  if (has('folder') && (has('mail') || has('message'))) {
    const flag = /^(?:flag|unflag|marca(?:r)? para seguimiento)\b|フラグを(?:付け|外し|立て)て$/u.test(text);
    const categorize = has('category') && /^(?:apply|categorize|assign|add|aplica|asigna|anade|agrega)\b|分類.*(?:付け|追加し)て$/u.test(text);
    if (flag || categorize) return mailbox && !has('rule') && flag !== categorize &&
      /\b(?:message|email|correo|mensaje)\b|メール|メッセージ/u.test(text) ?
      flag ? 'mail.folders.flag' : 'mail.folders.categorize' : null;
  }
  if (has('chat') && has('unread') && /^(?:mark|marca)\b|未読にして$/u.test(text)) {
    return oneOwner && has('teams') && /\b(?:after this|posteriores? a est[ea])\b|このメッセージ(?:より|の)後/u.test(text) ?
      'teams.markUnreadAfter' : null;
  }
  if (has('planner') && (has('step') || /チェック項目/u.test(text)) && /^(?:(?:tick|check) off|marca(?:r)? )|チェック(?:を入れて|項目を(?:オン|完了)にして)$/u.test(text)) {
    return oneOwner && !has('todo') && !/\b(?:unchecked|incomplete|pendiente)\b|未完了/u.test(text) ? 'tasks.planner.checkStep' : null;
  }
  if (has('planner') && has('bucket') && has('task') &&
      /^(?:move|place|put|mueve|coloca|pon)\b|(?:並べ替え|移動し)て$/u.test(text)) {
    return /\b(?:same|mismo) (?:planner )?(?:bucket|deposito|cubo)\b|同じバケット/u.test(text) &&
      /\b(?:above|below|before|after|encima|debajo|antes|despues)\b|の(?:上|下|前|後)/u.test(text) ?
      'tasks.planner.moveInBucket' : null;
  }
  if (has('excel') && has('root') && has('files') && /\b(?:excel workbook|xlsx file|libro de excel)\b|excelブック/u.test(text) &&
      /^(?:make|create|turn)\b|\bcrea(?:r)? (?:un )?(?:nuevo )?libro\b|ブックを(?:作|新規)/u.test(text)) {
    return oneOwner && /onedrive/u.test(text) && !has('worksheet') && !has('table') &&
      !/\b(?:replace|overwrite|copy|macros?|formulas?|scripts?|sustituir|reemplaza)\b|上書き|コピー|マクロ|数式/u.test(text) ? 'files.xlsx.createInRoot' : null;
  }
}
