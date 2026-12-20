// Selection and detail can require different rights and different reference
// producers. Never use a generic field name or the size of a grant to choose.
export const selectorOnly = /^(?:mail\.(?:shared\.preview|attachments\.folderDetail)|sharepoint\.(?:(?:lists|sites)\.operations?|columns\.(?:site|list)Format|items\.titles|versions\.title|pages\.(?:vertical|column)(?:PartsAt|PartAtIndex|PositionAtIndex))|teams\.accessMembers?|files\.(?:shared|sharepoint)\.default\.(?:get|children|versions?|delta)|onenote\.(?:groups|sites)\.(?:text|resource)|tasks\.planner\.(?:bucket|progress|assignment)Order|calendar\.(?:availability\.(?:suggestions|selfSuggestions|selfSchedule)|(?:self|mailbox)\.reminders|mailbox\.view|self\.(?:eventPermissions?|permissions?))|people\.(?:(?:profile|colleague)\.summary|colleague\.\w+\.(?:select|detail)|contacts\.child(?:Companies|Categories)))$/;

// A requested result field distinguishes child details from their parent
// collections. Evaluate it only within the selected provider and subject.
const size = /\b(?:size|bytes?|how (?:big|large)|tamano|ocupa|pesa)\b|サイズ|大きさ|容量/;
const history = /\b(?:history|versions|versiones|historial)\b|履歴|各バージョン|一覧/;
const colleague = /\b(?:colleague|coworker|co-worker|colega|companero|companera)\b|同僚/;
const pick = /\b(?:select|pick|choose|elegir|elige|selecciona\w*)\b|選択|選ぶ/;
const changed = /\b(?:modified|updated?|changed|modificacion|actualizacion|cambio)\b|更新日|更新時|変更日/;
const named = /\b(?:display name|nombre visible)\b|表示名/;
const preferences = /preferred language|language preference|idioma preferido|preferencia de idioma|優先言語/;
const fields: [string, RegExp, RegExp][] = [
  ['languages', /\b(?:language|idioma|proficiency|dominio)\b|言語|習熟度/, /proficiency|dominio|習熟/],
  ['skills', /\b(?:skill|aptitud|habilidad)\b|スキル/, /mentoring|proficiency|mentoria|指導|習熟/],
  ['projects', /project|proyecto|プロジェクト/, /collaboration|colaboracion|協力|共同作業/],
  ['interests', /interest|interes|関心分野/, /mentoring|mentoria|指導/],
  ['positions', /job|position|role|puesto|cargo|職歴|在職/, /dates|fechas|在職期間|勤務期間/],
  ['education', /school|education|graduation|educativo|escuela|graduacion|学校|卒業/, /graduation|graduacion|卒業/],
  ['certifications', /certification|certificacion|認定資格/, /validity|expiration|vigencia|有効/],
  ['awards', /award|premio|賞/, /issu(?:er|ed)|awarded|dates?|emisor|concedi|otorg|fechas?|授与|日付|受賞日/],
  ['patents', /patent|特許/, /issuer|status|pending|granted|emisor|estado|pendiente|concedid|状態|発行|出願|取得済/],
  ['publications', /publication|publicacion|出版/, /publisher|dates|editorial|fechas|出版元|日付/],
  ['names', named, /language|idioma|言語/],
  ['account', preferences, changed],
  ['emails', /work email|correo laboral|勤務先メール/, changed],
  ['phones', /business phone|work phone|fax|telefono laboral|telefono o fax|勤務先.*電話|ファクス/, changed],
  ['addresses', /work region|region laboral|勤務地域/, changed],
  ['webAccounts', /web service|servicio web|ウェブサービス/, changed],
  ['websites', /website|site by name|sitio.*nombre|sitio del perfil|ウェブサイト|サイトを選択/, changed],
];

function profile(q: string) {
  const folder = /subfolder|subcarpeta|サブフォルダ/.test(q);
  if (folder && /contact|連絡先/.test(q)) {
    if (/compan(?:y|ies)|empresas?|会社/.test(q)) return 'people.contacts.childCompanies';
    if (/categories|categorias|分類項目/.test(q)) return 'people.contacts.childCategories';
  }
  const other = colleague.test(q);
  const mine = /\b(?:my (?:work |professional )?profile|mi perfil)\b|(?:自分|私)の(?:仕事用|職場の)?プロフィール/.test(q);
  if (/\b(?:names|nombres)\b|表示名|名前|氏名/.test(q) && /skills|aptitudes|habilidades|スキル/.test(q))
    return other === mine ? null : other ? 'people.colleague.summary' : 'people.profile.summary';
  if (!other) return;
  // Preference and display-name language are attributes of their parent,
  // not entries from the colleague's list of spoken languages.
  const items = fields.filter(([key, field]) => field.test(q) &&
    (key !== 'languages' || !preferences.test(q) && !named.test(q)));
  if (!items.length) return;
  if (mine || items.length !== 1 || /email address|phone number|street address|url|enlace|direccion de correo|numero de telefono|電話番号|メールアドレス|住所/.test(q)) return null;
  const [key,, detail] = items[0]!;
  const choose = pick.test(q) || /entry type|check for|tipo de registro|buscar un registro|登録の有無|登録を確認/.test(q);
  if (choose && detail.test(q)) return null;
  if (!choose && !detail.test(q)) return;
  return 'people.colleague.' + key + (choose ? '.select' : '.detail');
}

function library(q: string) {
  if (!/\b(?:library|biblioteca)\b|ライブラリ/.test(q) || !/\b(?:default|main|principal|predeterminada)\b|既定|標準/.test(q)) return;
  const site = /sharepoint|\b(?:site|sitio)\b|サイト/.test(q);
  const group = /\b(?:group|grupo)\b|グループ/.test(q);
  const version = /versions?|versiones|バージョン/.test(q);
  const delta = /\b(?:changes|delta|cambios|changed since|cambiado desde)\b|差分|変更を追跡|前回.*(?:変わ|変更|更新)/.test(q);
  const folder = /\b(?:folder|carpeta)\b|フォルダ/.test(q);
  const item = /\b(?:file|item|archivo|elemento|documento?)\b|項目|ファイル|文書/.test(q);
  if (!version && !delta && !folder && !item) return;
  if (site === group || /teams|onedrive|download|permissions?|links?|descargar|permisos|enlaces|チーム|ダウンロード|権限|リンク/.test(q)) return null;
  const prefix = site ? 'files.sharepoint.default.' : 'files.shared.default.';
  if (version) return delta ? null : prefix + (history.test(q) ? 'versions' : 'version');
  if (delta) return prefix + 'delta';
  if (folder && /\b(?:list|inside|within|contents|files|items|documents|ver|contenido|dentro|archivos|elementos|documentos)\b|一覧|中身|フォルダー?内/.test(q)) return prefix + 'children';
  if (item && (size.test(q) || /metadata|inspect|details|metadatos|consultar|詳細|確認/.test(q))) return prefix + 'get';
}

function siteRead(q: string) {
  if (!/sharepoint|シェアポイント/.test(q)) return;
  const list = /\blist\b|\blista\b|リスト/.test(q.replace(/^(?:sharepoint · )?list /, ''));
  const site = /\b(?:site|sitio)\b|サイト/.test(q);
  if (/\b(?:operations?|operacion(?:es)?)\b|操作|処理/.test(q) && /track|progress|follow|seguir|seguimiento|追跡|進捗|進み具合/.test(q)) {
    if (list === site) return null;
    const plural = /operations|operaciones|一覧/.test(q);
    return 'sharepoint.' + (list ? 'lists.' : 'sites.') + (plural ? 'operations' : 'operation');
  }
  const numeric = /number|numeric|currency|monetario|数値|通貨/.test(q);
  const precision = /decimal|precision|小数|桁数/.test(q);
  if (/column|列/.test(q) && (numeric && precision || /format|書式/.test(q) && (numeric || /date|fecha|日付/.test(q))))
    return list === site ? null : 'sharepoint.columns.' + (list ? 'listFormat' : 'siteFormat');
  if (/item|elemento|entries|entradas|項目/.test(q) && /title|titulo|called|se llamaba|タイトル/.test(q)) {
    if (/version|バージョン/.test(q)) return 'sharepoint.versions.title';
    if (list && /titles|titulos|一覧/.test(q)) return 'sharepoint.items.titles';
  }
  if (!/web parts?|elementos? web|elemento (?:lateral|de columna)|web\s*パーツ/.test(q)) return;
  const sidebar = /sidebar|vertical|lateral|縦セクション/.test(q);
  const column = /column|列/.test(q);
  if (sidebar && column) return null;
  if (!sidebar && !column) return;
  const prefix = 'sharepoint.pages.' + (sidebar ? 'vertical' : 'column');
  if (/recheck|confirm|verify|verificar|confirmar|再確認/.test(q) && /position|posicion|位置/.test(q)) return prefix + 'PositionAtIndex';
  if (/index|indice|指定位置|インデックス/.test(q)) return prefix + 'PartAtIndex';
  if (/identify|identificar|types|tipos|種類/.test(q)) return prefix + 'PartsAt';
}

function schedule(q: string, self: boolean) {
  const location = /\b(?:work(?:place| location)|lugar de trabajo|ubicacion laboral)\b|勤務場所|勤務地/.test(q);
  if (location && /calendar|予定表|カレンダー/.test(q) &&
      /\b(?:share[sd]?|visibility|visible|disclose\w*|compart\w*|visibilidad)\b|公開|共有/.test(q))
    return /shared calendar|calendario compartido|共有予定表|(?:their|his|her) work|他人|同僚/.test(q) ? null : 'calendar.work.visibility';
  const reminder = /reminder|recordatorio|通知時刻|リマインダー/.test(q);
  const box = /mailbox|buzon|メールボックス/.test(q);
  if (reminder && (box || self)) return /shared|delegated|compartid|delegad|共有|代理|dismiss|snooze|descartar|posponer|解除|スヌーズ/.test(q) || box && self ? null :
    self ? 'calendar.self.reminders' : 'calendar.mailbox.reminders';
  const primary = /(?:default|primary) calendar|calendario (?:predeterminado|principal)|既定の予定表/.test(q);
  const event = /\b(?:events?|eventos?)\b|予定(?!表)/.test(q);
  const owned = /\b(?:my (?:default |primary )?calendar|mi calendario)\b|(?:私|自分)の(?:既定の)?予定表/.test(q);
  if ((self || owned) && /calendar|calendario|予定表/.test(q) && /access|permissions?|sharing role|acceso|permisos?|共有先|共有権限|アクセス権/.test(q)) {
    if (box || /secondary|other calendar|delegated|shared calendar|secundario|compartido|共有予定表|代理/.test(q)) return null;
    if (primary === event) return null;
    const list = /list|who|recipients|delegates|ver el acceso|quien|destinatarios|共有先|誰|一覧/.test(q);
    return 'calendar.self.' + (event ? 'eventPermission' : 'permission') + (list ? 's' : '');
  }
  if (!self && primary && event && box && /by date|por fecha|期間/.test(q)) return 'calendar.mailbox.view';
  if (self && /free and busy|free.busy|disponibilidad|空き時間/.test(q)) return 'calendar.availability.selfSchedule';
  if (/\b(?:meet|meeting|reunion|reunir\w*)\b|会議|打ち合わせ|ミーティング/.test(q) && /(?:(?<![0-9])30[ -]?(?:minute|minuto|分)|half.hour|media hora)/.test(q) &&
      /suggest|slots?|find|availability|busca|horarios|huecos?|sugier|suger|候補|空き/.test(q)) return self ? 'calendar.availability.selfSuggestions' : 'calendar.availability.suggestions';
}

export function selectorRead(q: string, self: boolean) {
  const hits = [profile(q), library(q), siteRead(q), schedule(q, self)];
  const mail = /\b(?:mail|e-?mail|inbox|correo|bandeja de entrada)\b|受信|メール/.test(q);
  const delegated = /delegat|delegad|shared|compartid|代理アクセス|共有/.test(q);
  const folder = /\b(?:folder|carpeta)\b|フォルダ/.test(q);
  const message = mail || /message|mensaje/.test(q);
  if (delegated && /preview|snippet|extracto|vista previa|プレビュー/.test(q))
    hits.push(!message || /calendar|meeting|reunion|channel|chat|canal|予定表|会議|チャネル|チャット/.test(q) || folder ? null : 'mail.shared.preview');
  const singleAttachment = /selected|listed|details|one attachment|an attachment|un adjunto|seleccionado|detalles|選択した/.test(q) ||
    /メールフォルダ/.test(q) && /添付ファイルを確認/.test(q);
  if (mail && folder && /attachment|adjunto|添付/.test(q) &&
      (size.test(q) || singleAttachment))
    hits.push(delegated || /download|content|descargar|contenido|本文|ダウンロード|teams|sharepoint|onenote|planner|to do|チャネル|チャット/.test(q) ? null : 'mail.attachments.folderDetail');
  if (/channel|canal|チャネル/.test(q) && /indirect|inherited|間接|継承/.test(q) && /member|miembro|メンバー/.test(q)) {
    if (pick.test(q)) hits.push('teams.accessMembers');
    else if (/roles?|役割/.test(q)) hits.push('teams.accessMember');
  }
  if (/\bplanner\b/.test(q) && (/order|orden|順序|並び順/.test(q) || /view|vista|ビュー/.test(q) && /position|posicion|位置/.test(q))) {
    // A reorder command outside the recognized changes is not a view request.
    if (/\b(?:reorder|reorden\w*)\b/.test(q)) return null;
    const views = [/bucket|deposito|バケット/, /progress|progreso|進捗|進行状況/, /assignment|asignacion|担当者/];
    const viewsFound = views.filter(view => view.test(q));
    // Order can also be a verb inside a task title. Without a view
    // dimension it gives no evidence for or against a different intent.
    if (viewsFound.length) hits.push(viewsFound.length === 1 ? 'tasks.planner.' + ['bucket', 'progress', 'assignment'][views.indexOf(viewsFound[0]!)] + 'Order' : null);
  }
  const found = hits.filter(id => id !== undefined);
  if (!found.length) return;
  if (found.length !== 1 || /@|other user|another account|otro usuario|otra cuenta|別のアカウント|他のユーザー/.test(q)) return null;
  const id = found[0];
  if (self && id && !id.startsWith('calendar.self.') && !id.startsWith('calendar.availability.self')) return null;
  return id;
}
