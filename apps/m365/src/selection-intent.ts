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
  workspace: ['isWheelChairAccessible', 'capacity'],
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
  const many = /\b(messages|posts|replies|mensajes|publicaciones|respuestas|all|todos|todas)\b|一覧|すべて/.test(q);
  const body = /\b(body|wording|contents?|text|says?|written|quoted|dice|decia|texto|contenido|cuerpo)\b|本文|文面|内容|書いて|書かれ/.test(q);
  // A property identifies the result shape, while the requested parent
  // determines the references required to select it.
  if (has('webinar') || has('townhall')) {
    const kind = has('webinar') ? 'webinar' : 'townhall';
    if (/\b(?:waitlist|waiting list|capacity|registration limit|approval|lista de espera|aforo|plazas|aprobacion)\b|定員|承認|キャンセル待ち/.test(q))
      return request('meetings.' + kind + 's', [kind + 'Id'], 'registration');
  }
  if (has('calendar') || has('event')) {
    if (has('attachment') && !has('shared')) return request('calendar', ['eventId'], 'attachment');
    if (has('room') && /\b(?:capacity|wheelchair|accessible|aforo|capacidad|accesible)\b|定員|車いす|車椅子/.test(q))
      return request('calendar.places', [], 'workspace');
  }
  if (has('excel') && /\b[a-z]{1,3}[1-9]\d{0,6}\b/.test(q) &&
      /\b(?:formulas?|values?|valores?)\b|数式|値/.test(q))
    return request('excel.worksheet', ['driveId', 'driveItemId', 'worksheetId', 'address'], 'grid');
  if (has('mail') && has('hours') && !has('message') && !has('delegatedInbox'))
    return request('mail.settings', [], 'hours');
  if (has('teams') || has('chat') || has('channel')) {
    const chat = has('chat');
    if (chat && has('channel') || has('folder') || has('mail') || has('calendar')) return;
    const source = chat ? ['chatId'] : ['teamId', 'channelId'];
    if (has('member') || has('records') || /\b(persona|participant|participante)\b|参加者/.test(q)) {
      if (chat && has('presence')) return request('teams', ['userId'], 'online');
      if (/\b(roles?|rol|papel|funcion)\b|役割|ロール/.test(q)) {
        const collective = /\b(?:each|every|members|participants|cada|miembros|participantes)\b|一覧|全員|それぞれ/.test(q);
        const selected = !collective && (has('detail') || /\b(?:this|that|este|esta|ese|esa)\b|この|その/.test(q));
        return request('teams', selected ? [...source, 'memberId'] : source, 'role');
      }
    }
    if (has('chat') && /\b(hidden|visibility|ocult[oa]|visible|visibilidad)\b|非表示|表示状態/.test(q))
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
    const owner = has('folder') ? ['folderId', 'contactId'] : ['contactId'];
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
    if (timestamp || has('detail')) {
      if (/\b(created|creo|creada|creacion)\b|作成/.test(q)) return request('onenote', ['pageId'], 'created');
      if (/\b(changed|modified|updated|modifico|actualizo)\b|更新|変更/.test(q))
        return request('onenote', ['pageId'], 'modified');
    }
  }
  if (has('todo') && has('step') && timestamp) return request('tasks.todo', ['todoListId', 'todoTaskId', 'stepId'], 'checked');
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
    if (has('duration')) return request('meetings', ['reportId'], 'duration');
    if (has('count') && has('detail')) return request('meetings', ['reportId'], 'participants');
  }
  if ((has('mail') || has('message')) && !has('note') && !has('todo') && !has('planner')) {
    if (has('folder') && has('count') && has('unread')) return request('mail', ['folderId'], 'unreadCount');
    const owner = has('folder') ? ['folderId', 'messageId'] : ['messageId'];
    if (!many && /\b(?:been read|already read|read status|marked as read|leid[oa]|estado de lectura)\b|既読/u.test(q))
      return request('mail', owner, 'readStatus');
    if (has('draft') && !many) return request('mail', owner, 'draftStatus');
    if (has('attachment') && (/\b(does|whether|has|have|tiene|hay|incluye|lleva)\b|有無|ある|付いて/.test(q)) &&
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
  // Scope is not encoded in the returned fields of shared notebooks.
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
  if (!request.references.every(key => shape.references.has(key)) ||
      !request.fields.some(field => shape.fields.has(field))) return 0;
  // A match requiring an additional selected object is less specific.
  return shape.references.size === request.references.length ? 48 : 12;
}
