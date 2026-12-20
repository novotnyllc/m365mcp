// A list and its selected item can have almost identical labels. Compare
// requested properties to actual result fields, scoped by the entity and
// the chain of references required to retrieve it. Never inspect grant data.
import type { Operation } from '@m365mcp/graph/src/mail.ts';

type Descriptor = Pick<Operation, 'args' | 'result' | 'op'>;
type Request = { workload: string; references: string[]; fields: string[]; shared: boolean };
type Shape = { references: Set<string>; fields: Set<string> };
const shapes = new WeakMap<Descriptor, Shape>();

// Roles are tied to protocol fields rather than to individual operations.
// Multiple properties may satisfy the same request (e.g. work/mobile phone).
const properties = {
  body: ['text', 'body', 'content'],
  role: ['roles', 'role'],
  messageExtras: ['mentions', 'attachments'],
  registration: ['isWaitlistEnabled', 'isManualApprovalEnabled', 'capacity'],
  grid: ['values', 'formulas'],
  hours: ['daysOfWeek'],
  attachment: ['isInline', 'contentType'],
  embedded: ['id'],
  hidden: ['isHidden', 'viewpoint'],
  archived: ['isArchived'],
  online: ['availability', 'activity'],
  attachmentStatus: ['hasAttachments'],
  readStatus: ['isRead'],
  completion: ['completedDateTime'],
  draftStatus: ['isDraft'],
  unreadCount: ['unreadItemCount'],
  job: ['jobTitle'],
  telephone: ['businessPhones', 'mobilePhone'],
  dimensions: ['width', 'height'],
  pixels: ['base64'],
  created: ['createdDateTime'],
  modified: ['lastModifiedDateTime', 'lastUpdatedDateTime'],
  checked: ['checkedDateTime'],
  assignees: ['assigneeCount', 'assignedToMe'],
  description: ['description'],
  progress: ['percentComplete'],
  participants: ['totalParticipantCount'],
  duration: ['totalAttendanceInSeconds', 'attendanceIntervals'],
};

export function selectionIntent(text: string, keys: ReadonlySet<string>): Request | undefined {
  const q = text.replace(/\p{Script=Latin}+/gu, part => part.normalize('NFD').replace(/\p{M}/gu, ''));
  const has = (name: string) => keys.has(name);
  const request = (workload: string, references: string[], role: keyof typeof properties): Request =>
    ({ workload, references, fields: properties[role], shared: has('shared') });
  const timestamp = /\b(when|date|time|timestamp|cuando|fecha|hora|dia)\b|日時|いつ|時刻/.test(q);
  const many = /(?:投稿|内容|メッセージ)への返信/.test(q) || has('enumerate') || /\b(messages|posts|replies|mensajes|publicaciones|respuestas|all|todos|todas)\b|一覧|すべて/.test(q);
  const body = /\b(body|wording|contents?|text|says?|written|quoted|dice|decia|texto|contenido|cuerpo)\b|本文|文面|内容|書いて|書かれ/.test(q);
  // A property identifies the result shape, while the requested parent
  // determines the references required to select it.
  if (has('webinar') || has('townhall')) {
    const kind = has('webinar') ? 'webinar' : 'townhall';
    if (has('attendance') && has('duration'))
      return request('meetings.' + kind + 's', [kind + 'Id', 'sessionId', 'reportId'], 'duration');
    if (/\b(?:waitlist|waiting list|capacity|registration limit|approval|lista de espera|aforo|plazas|aprobacion)\b|定員|承認|キャンセル待ち/.test(q))
      return request('meetings.' + kind + 's', [kind + 'Id'], 'registration');
  }
  if ((has('calendar') || has('event')) && has('attachment') && !has('shared')) {
    const owner = has('group') ? ['calendarGroupId', 'calendarId'] : has('named') ? ['calendarId'] : [];
    return request('calendar', [...owner, 'eventId'], 'attachment');
  }
  if (has('excel') && /\b[a-z]{1,3}[1-9]\d{0,6}\b/.test(q) &&
      /\b(?:formulas?|values?|valores?)\b|数式|値/.test(q))
    return request('excel.worksheet', ['driveId', 'driveItemId', 'worksheetId', 'address'], 'grid');
  if (has('mail') && !has('meetings') && has('hours') && !has('locale') && !has('message') && !has('delegatedInbox'))
    return request('mail.settings', [], 'hours');
  if (has('teams') || has('chat') || has('channel')) {
    const chat = has('chat');
    if (chat && has('channel') || has('folder') || has('mail') || has('calendar')) return;
    const source = chat ? ['chatId'] : ['teamId', 'channelId'];
    if (has('member') || has('records') || /\b(persona|participant|participante)\b|参加者/.test(q)) {
      if (chat && has('presence')) return request('teams', ['userId'], 'online');
      if (/\b(roles?|rol|papel|funcion)\b|役割|ロール/.test(q)) {
        if (has('channel') && has('all')) return;
        const collective = /\b(?:each|every|members|participants|cada|miembros|participantes)\b|一覧|全員|それぞれ/.test(q);
        const selected = !collective && (has('detail') || /\b(?:this|that|este|esta|ese|esa)\b|この|その/.test(q));
        return request('teams', selected ? [...source, 'memberId'] : source, 'role');
      }
    }
    if (has('chat') && !many && !/\bchats\b/.test(q) && /\b(hidden|visibility|ocult[oa]|visible|visibilidad)\b|非表示|表示状態/.test(q))
      return request('teams', source, 'hidden');
    if (/\b(archived|archiv[ao]|archivad[oa])\b|アーカイブ/.test(q))
      return request('teams', has('channel') ? source : ['teamId'], 'archived');
    if (!many && (has('message') || has('reply') || has('post'))) {
      const message = [...source, 'messageId', ...(!chat && has('reply') ? ['replyId'] : [])];
      if (/\b(inline|embedded|insertad[ao]s?|incrustad[ao]s?)\b|埋め込|インライン/.test(q))
        return request('teams', message, 'embedded');
      if (has('attachment') || has('files') || /\b(?:mentioned|mentions|mencion\w*)\b|メンション/.test(q))
        return request('teams', message, 'messageExtras');
      if (body) return request('teams', message, 'body');
    }
  }
  if (has('contact')) {
    const owner = has('shared') ? ['userId', 'folderId', 'contactId'] : has('folder') ? ['folderId', 'contactId'] : ['contactId'];
    if (has('photo') || has('image')) {
      const size = has('sizes') || /\b(mide|medidas|ancho|alto|pixels?)\b|大きさ|幅|高さ/.test(q);
      return request('people', owner, size ? 'dimensions' : 'pixels');
    }
    if (/\b(number|phone|mobile|telephone|numero|telefono|movil)\b|電話|携帯/.test(q))
      return request('people', owner, 'telephone');
    if (/\b(job title|position|cargo|puesto|profesion)\b|役職|職種/.test(q)) return request('people', owner, 'job');
  }
  if (has('notebook') || has('onenote')) {
    if (!has('page')) return;
    if (body) return request('onenote', ['pageId'], 'body');
    if (many || has('section') && !has('detail')) return;
    if (timestamp || has('detail')) {
      if (/\b(created|creo|creada|creacion)\b|作成/.test(q)) return request('onenote', ['pageId'], 'created');
      if (/\b(changed|modified|updated|modifico|actualizo)\b|更新|変更/.test(q))
        return request('onenote', ['pageId'], 'modified');
    }
  }
  if (has('todo') && has('step') && timestamp) return request('tasks.todo', ['todoListId', 'todoTaskId', 'stepId'], 'checked');
  if (has('planner') && has('assigned') && !has('selectedObject') &&
      (many || /\b(?:tasks|cards|tareas|tarjetas)\b/.test(q))) return;
  if (has('task') && !has('step') && !has('history') && has('planner') !== has('todo') &&
      /\b(?:complete[ds]?|done|finished|completion|completad[oa]|completo|termino|finalizad[oa])\b|完了|終わった|終了/u.test(q) &&
      !/\b(?:tasks|cards|tareas|tarjetas)\b|一覧/.test(q))
    return has('planner') ? request('tasks.planner', ['plannerTaskId'], 'completion') :
      request('tasks.todo', ['todoListId', 'todoTaskId'], 'completion');
  if (has('planner') && has('task') && !has('history')) {
    if (has('assigned') && has('count')) return request('tasks.planner', ['plannerTaskId'], 'assignees');
    if (/\b(description|descripcion)\b|説明/.test(q)) return request('tasks.planner', ['plannerTaskId'], 'description');
    if (/\b(percent|percentage|porcentaje|progress|progreso)\b|進捗/.test(q))
      return request('tasks.planner', ['plannerTaskId'], 'progress');
  }
  if (has('meetings') && has('attendance') && !has('mail') && !has('folder')) {
    if (has('duration')) return request('meetings', ['meetingId', 'reportId'], 'duration');
    if (has('count') && has('detail')) return request('meetings', ['meetingId', 'reportId'], 'participants');
  }
  if ((has('mail') || has('message')) && !has('note') && !has('todo') && !has('planner')) {
    if (has('folder') && has('count') && has('unread')) return request('mail', ['folderId'], 'unreadCount');
    const owner = has('delegatedInbox') ? ['userId', 'folderId', 'messageId'] :
      has('folder') ? ['folderId', 'messageId'] : ['messageId'];
    if (!many && !has('unread') && /\b(?:been read|already read|read status|marked as read|leid[oa]|estado de lectura)\b|既読/u.test(q))
      return request('mail', owner, 'readStatus');
    if (has('draft') && many && has('folder')) return request('mail', ['folderId'], 'draftStatus');
    if (has('draft') && !many) return request('mail', owner, 'draftStatus');
    if (has('attachment') && !has('sizes') && (/\b(does|whether|has|have|tiene|hay|incluye|lleva)\b|有無|ある|付いて/.test(q)) &&
        !/\b(what|which|que|cuales)\b|何|どの/.test(q)) return request('mail', owner, 'attachmentStatus');
  }
}

// Compare the fields of each result item, not identically named fields
// nested inside an attachment or another child object.
function itemFields(result: string) {
  const fields = new Set<string>();
  let depth = 0;
  for (const match of result.matchAll(/[{}]|\b(\w+)\??:/g)) {
    if (match[0] === '{') depth++;
    else if (match[0] === '}') depth--;
    else if (depth === 2 && match[1]) fields.add(match[1]);
  }
  return fields;
}

export function propertyScore(request: Request | undefined, action: Descriptor): number {
  if (!request || !action.op.startsWith(request.workload + '.')) return 0;
  // Scope, user-specific views and incremental feeds can differ even when
  // reference and result fields coincide.
  if (request.workload === 'teams' && action.op.startsWith('teams.myChat')) return 0;
  if (request.workload === 'mail' && action.op.endsWith('.delta')) return 0;
  if (request.workload === 'onenote' && action.op.startsWith('onenote.shared') !== request.shared) return 0;
  // Embedded media lists expose only opaque IDs. A parent message also
  // contains an ID and may describe ordinary file attachments.
  if (request.fields === properties.embedded && !action.op.endsWith('Hosted')) return 0;
  let shape = shapes.get(action);
  if (!shape) {
    const required = action.args.required;
    shape = {
      references: new Set(Array.isArray(required) ? required.filter(key => typeof key === 'string' && (key.endsWith('Id') || key === 'address')) : []),
      fields: itemFields(action.result),
    };
    shapes.set(action, shape);
  }
  // The inherited membership projection does not identify a direct member.
  if (request.fields === properties.role && !shape.fields.has('id')) return 0;
  if (!request.references.every(key => shape.references.has(key)) ||
      !request.fields.some(field => shape.fields.has(field))) return 0;
  // Requiring an extra selected object changes the granularity of a read.
  return shape.references.size === request.references.length ? 48 : 0;
}
