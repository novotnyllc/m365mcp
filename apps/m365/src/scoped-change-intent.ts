// These actions share nouns with other rights. Require a complete directive
// before considering any grant, so a missing right never changes the target.
const directives: Record<string, RegExp> = {
  'calendar.dismissReminder': /^(?:dismiss (?:my |this |the )?(?:calendar|outlook) reminder|descarta(?:r)? (?:este |el )?recordatorio de(?:l calendario| outlook)|(?:予定表|カレンダー|outlook)の(?:この)?リマインダーを(?:解除|消去)して)$/u,
  'calendar.snoozeReminder': /^(?:snooze (?:my |this |the )?(?:calendar|outlook) reminder|(?:pospon|posponer|aplaza) (?:este |el )?recordatorio de(?:l calendario| outlook)|(?:予定表|カレンダー|outlook)の(?:この)?リマインダーを(?:延期|スヌーズ)して)$/u,
  'files.xlsx.createInRoot': /^(?:(?:make|create) (?:a |an )?(?:new )?(?:excel workbook|xlsx file) (?:at|in) (?:the (?:root|top) of onedrive|(?:my )?onedrive root)|crea(?:r)? un (?:nuevo )?libro de excel en la raiz de onedrive|onedriveの(?:直下|ルート)に(?:新しい)?excelブックを(?:作って|作成して))$/u,
  'mail.copy': /^(?:copy (?:this |the |an? )?(?:email|mail message) (?:to|into) (?:another|a different|a) folder|copia(?:r)? (?:el|este|un) correo a (?:otra|una) carpeta|(?:この)?メールを(?:別の)?フォルダー?にコピーして)$/u,
  'mail.folders.categorize': /^(?:(?:apply a category to|categorize) (?:this|the) (?:email|message) in (?:this|the) folder|aplica una categoria al correo (?:en|de) (?:esta|la) carpeta|(?:この)?フォルダー?(?:内)?のメールに分類を付けて)$/u,
  'mail.folders.flag': /^(?:flag (?:this|the) (?:email|message) in (?:this|the) folder|marca para seguimiento el correo (?:de|en) (?:esta|la) carpeta|(?:この)?フォルダー?(?:内)?のメールにフラグを付けて)$/u,
  'mail.rules.createCategory': /^(?:create a disabled (?:outlook |inbox )?rule to (?:apply|assign) a category|crea una regla desactivada (?:de outlook )?para asignar una categoria|(?:outlookで)?分類を付ける(?:停止中|無効)のルールを(?:作って|作成して))$/u,
  'teams.markUnreadAfter': /^(?:mark (?:the )?teams chat messages after this (?:one|message) (?:as )?unread|marca como no leidos los mensajes del chat de teams posteriores a este(?: mensaje)?|teamsのチャットでこのメッセージ(?:より|の)後を未読にして)$/u,
  'tasks.planner.moveBucket': /^(?:reorder (?:a|this|the) (?:planner bucket|bucket in planner)|reordena (?:un|el|este) (?:deposito|cubo) de planner|plannerのバケット(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveInBucket': /^(?:reorder (?:a|this|the) planner task (?:within|in) its bucket|reordena (?:la|una|esta) tarea de planner en su (?:deposito|cubo)|plannerのバケット内でタスク(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveInProgress': /^(?:reorder (?:a|this|the) planner task (?:within|in) its progress column|reordena (?:la|una|esta) tarea de planner en su columna de progreso|plannerの進捗列でタスク(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.moveUnassigned': /^(?:reorder (?:an|this|the) unassigned (?:planner task|task in planner)|reordena (?:la|una|esta) tarea sin asignar de planner|plannerの未割り当てタスク(?:の順番を変えて|を並べ替えて))$/u,
  'tasks.planner.checkStep': /^(?:check off (?:a|the|this) planner checklist (?:step|item)|marca (?:un|el|este) paso de la lista de planner|plannerのチェック項目を(?:オン|完了)にして)$/u,
};

export const directiveIds = Object.freeze(Object.keys(directives));

export function scopedChange(request: string) {
  const text = request.replace(/(?:ください)?[.!。]?$/u, '');
  return directiveIds.find(id => directives[id]!.test(text));
}
export function requiresDirective(id: string) {
  return Object.hasOwn(directives, id);
}
