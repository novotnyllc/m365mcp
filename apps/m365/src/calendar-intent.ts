// A short answer can occur between the verb and its recipient. Consume it
// as a unit both when checking negation and when locating the addressee.
export const shortResponse = /^(?:(?:reply|respond|answer|say|rsvp)(?: with an?)?|send an?|(?:di|dile|responde|contesta) que|(?:envia|manda) un) (yes|no|si|maybe)\b/u;

function calendarTarget(recipient: string) {
  // A meeting named in a later topic clause does not identify the addressee.
  const [target = ''] = recipient.split(/\s+(?:about|regarding|for|concerning|before|after|during|until|at|in|on|from|to|with|sobre|acerca de)\s+/u, 1);
  if (/\b(?:and|or|y|o|u)\b/u.test(target)) return false;
  // Match the role as the head of the whole recipient phrase. A role
  // used as a modifier does not identify the organizer of this event.
  return /^(?:(?:the|this|that|my) )?(?:(?:meeting|calendar) )?(?:organi[sz]er|host)(?: of (?:the|this|that) (?:meeting|event|invitation))?$/u.test(target) ||
    /^(?:(?:la|el|esta|esa|mi) )?(?:organizadora?|anfitriona?)(?: de (?:la|esta) (?:reunion|invitacion)| del evento)?$/u.test(target) ||
    /^(?:(?:la|esta|esa|mi) )?(?:invitacion|reunion)(?: (?:de|del) (?:la )?[a-z]+(?: [a-z]+)?)?(?: en (?:mi|el) calendario(?: principal| predeterminado)?)?$/u.test(target) ||
    /^(?:(?:the|this|that|my|our|an?) )?(?:(?:meeting|calendar) )?(?:invitation|invite|meeting)$/u.test(target) ||
    // Only the invitation noun can carry a short, directly attached title.
    /^the (?:[a-z]+ ){1,2}(?:invitation|invite)$/u.test(target);
}

// A calendar response goes to the organizer. An explicitly addressed
// message must not silently substitute that role for a person or group.
function otherAddressee(text: string, tail?: string) {
  // An additional communication has its own recipient and content.
  // The calendar response alone cannot satisfy both instructions.
  if (/\b(?:and(?: then)?|then|or) (?:tell|notify|inform|message|email|send|reply|explain)\b/u.test(text) ||
      /\b(?:y(?: luego)?|luego|o) (?:di|avisa|notifica|informa|comunica|envia|explica)(?:les?)?\b/u.test(text)) return true;
  // Parse the addressee separately from the reported attendance clause.
  // Only some response verbs can take a direct object without a preposition.
  const [lead = ''] = text.split(/\s+(?:(?:that|que)\s+|i\b|con (?:un )?(?:si|no|quiza)\b)/u, 1);
  // Spanish personal "a" is an address marker only after a Spanish
  // directive. Otherwise "a" could be an article, as in "send a no".
  const recipient = tail?.match(/^(?:to|al?) (.+)$/u)?.[1] ??
    lead.match(/^(?:dile|di|avisa|responde|contesta|comunica|confirma(?:le)?) al? (.+)$/u)?.[1] ??
    lead.match(/^\p{L}+(?: back)? (?:to|with) (.+)$/u)?.[1] ??
    lead.match(/^(?:tell|answer) (?!yes\b|no\b|maybe\b|i\b)(.+)$/u)?.[1];
  if (recipient && !calendarTarget(recipient)) return true;
  // Japanese addresses may precede the response or follow the quoted
  // attendance clause. Exclude the invitation itself and the host.
  if (/(?:さん|様|君|氏|担当者)(?:と|や)(?:主催者|開催者|オーガナイザー)[にへ]/u.test(text)) return true;
  // Cancellation already notifies all invitees. That recipient set
  // must not be treated as an organizer for an attendee's RSVP.
  const message = /(?:中止|取消|キャンセル)して/u.test(text)
    ? text.replace(/(?:出席依頼先|参加者全員)[にへ]通知して$/u, '') : text;
  const remaining = message.replace(/(?:主催者|開催者|オーガナイザー|会議|ミーティング|招待|招待状|予定表|カレンダー)[にへ]/gu, ' ');
  return /[にへ][^。!?]*(?:返信|回答|返答|返事|答え|伝え|連絡|通知|送っ|送信)/u.test(remaining);
}

// Accept already sends the organizer an affirmative RSVP. Bind only
// that same recipient and polarity, never a separate message or reason.
export function acceptance(text: string) {
  if (/^(?:accept|acepta)\b/u.test(text)) return text
    .replace(/ and (?:tell|notify|inform) the organi[sz]er (?:that )?i(?:'ll| will) (?:attend|join)$/u, '')
    .replace(/ y (?:avisa|notifica|informa) (?:al organizador|a la organizadora) (?:de )?que (?:voy|asistire|participare)$/u, '');
  return text.replace(/(招待(?:状)?を(?:承諾|受諾)して) (?:出席|参加)すると(?:主催者|開催者)[にへ](?:知らせて|伝えて)$/u, '$1');
}

// Calendar changes distinguish personal events, organizers and attendees.
// This classifier supplies retrieval evidence only for an already registered
// choice. It cannot create rights or substitute for event-state validation.
export function calendarIntent(text: string, acts: ReadonlySet<string>, readOnly: boolean, virtualEvent: boolean) {
  // Polite declaratives can also be parsed as current-state descriptions.
  if (/(?:参加|出席|欠席)(?:します|しません|する予定です|できません)$|(?:出欠|参加)は未定です$/u.test(text)) return 'statement';
  if (readOnly) return;
  const privateEvent = /\b(?:personal|private|individual)\b.*\b(?:my|primary|default) calendar\b/.test(text) || /\b(?:appointment|cita|focus block|personal block|bloque de concentracion)\b|予約|集中時間|自分用の予定|一人で|自分だけ/u.test(text) ||
    /(?:カレンダー|予定表).*(?:時間|分).*個人/u.test(text);
  const noGuests = /\b(?:without|no|sin)\s+(?:any |sending |enviar )?(?:invit\w*|guests|attendees|asistentes|participants|participantes)\b|招待(?:状)?(?:を|は)?(?:せず|なし|しない|不要|いらない)|参加者なし/u.test(text);
  const meeting = /\b(?:meetings?|conference|call|reunion|reuniones|reunirnos|reunirse|videollamada|junta|attendees?|guests?|asistentes?|invitados?|participantes?)\b|会議|打ち合わせ|ミーティング|参加者|出席者|出席依頼(?:先|者)/u.test(text);
  const invitation = /\b(?:invitation|invite|invites|invitations|invita(?:r)?|invitacion|invitaciones|convocatoria|rsvp|organizer|organiser|organizador|anfitrion)\b|招待|主催者|出欠/u.test(text);
  const single = /\b(?:occurrence|instance|session|sesion|ocurrencia|instancia)\b|今回|この回|この一回/u.test(text);
  const event = /\b(?:event|evento|booking|slot|calendar|calendario|agenda)\b|予定(?!表)|イベント|カレンダー|予定表/u.test(text);
  if (/\b(?:sharepoint|onedrive|onenote|notebook|file|archivo|to do|todo|documents?|documentos?)\b|ファイル|ノートブック/u.test(text)) return;
  // Reserving a time block needs a time or duration. A reservation
  // alone could concern travel, a restaurant or a meeting room.
  const block = /\b(?:reserve|block|book|(?:bloquea|reserva)(?:me|nos)?)\b.*\b(?:hours?|minutes?|horas?|minutos?|tiempo|time)\b|(?:時間|分).*(?:確保|空けて)/u.test(text);
  // Polarity describes *what* to communicate. Require a separate,
  // affirmative request to communicate it. A prediction, explanation or
  // statement about attending must never change the attendee's response.
  const short = text.match(shortResponse);
  const response = !!short || /^(?:(?:tentatively )?accept|decline|reject|turn down|respond|reply|tell|say|send (?:(?:a|an) )?(?:yes|no|my response)|rsvp|mark|answer|confirm|count me in|put me down|acepta(?:r|la)?|rechazar?|declinar?|contesta|responde|dile|di|comunica|avisa|marca|confirma(?:r|le)?)\b/u.test(text) ||
    /(?:承諾|受諾|辞退|回答|返答|返事|返信|通知|連絡)(?:を)?(?:して(?:ください|ほしい)?|したい)$|(?:伝えて|断って|受けて|答えて)(?:おいて)?(?:ください|ほしい)?$|(?:返事|返答|回答)を.*(?:送って|送信して)(?:ください)?$/u.test(text);
  // An RSVP verb is not evidence of a calendar invitation. Virtual
  // event registration and calendar responses require distinct targets.
  if (virtualEvent && response) return 'conflict';
  if ((meeting || invitation || single || privateEvent) && response &&
      otherAddressee(text, short ? text.slice(short[0].length).trim() : undefined)) return 'conflict';
  if (!(privateEvent || meeting || invitation || single || event || block || virtualEvent)) return;
  if (block && /\b(?:table|mesa|hotel|restaurant|restaurante|room|sala|flight|vuelo)\b|会議室|ホテル|レストラン/.test(text)) return 'unsupported';
  // Distinguish creating an invitation with delivery by email from
  // emailing an existing invitation. The latter is not a calendar action.
  const scheduling = /\b(?:book|schedule (?:(?:a|an|my|the|new|our|this|weekly) )?meeting|arrange|set up|create|organize|organise|organiza(?:r)?|programa(?:r)?|crea(?:r)?|convoca(?:r)?)\b|開催し|設定し|作成し/u.test(text);
  // A standalone meeting does not create a calendar event or invite
  // attendees. Never substitute an invitation when the option is hidden.
  const online = meeting && /\b(?:online|virtual|en linea)\b|teams|オンライン/u.test(text);
  const standalone = /\b(?:standalone|stand-alone|independent|independiente)\b|独立|単独/u.test(text);
  if (online && (standalone || acts.has('create') || scheduling)) {
    if (!standalone || invitation || event || privateEvent ||
        /\b(?:with|guests?|attendees?|link|participants?|recurring|weekly|daily|invitados?|enlace|semanal|diaria)\b|招待|出席|参加者|毎週|毎日|リンク/u.test(text) ||
        ['delete', 'move', 'post', 'send', 'reply'].some(verb => acts.has(verb))) return 'unsupported';
    const target = /\b(?:create|make|schedule|set up|book|arrange|organize|organise) (?:(?:an?|new|standalone|stand-alone|independent|microsoft|teams|online|virtual) ){0,6}meeting\b|\b(?:crear?|organizar?|programar?) (?:una )?(?:nueva )?reunion\b|(?:会議|ミーティング)(?:を)?(?:作成|作っ|設定|開催|新規作成)/u;
    return target.test(text) ? 'standalone' : 'unsupported';
  }
  const medium = meeting && invitation && scheduling ?
    text.replace(/\b(?:by|via|por) (?:e-?mail|correo(?: electronico)?)\b|メール(?:で|にて)/gu, '') : text;
  if (invitation && /\b(?:e-?mail|correo)\b|メール/u.test(medium)) return 'unsupported';
  if (/\b(?:mail|email|correo|attachment|adjunto|folder|carpeta|task|tarea|planner|chat|channel|canal|post|transcript|recording|attendance)\b|メール|フォルダ|タスク|チャット|チャネル|文字起こし|録画|出席レポート/u.test(medium)) return;
  if (meeting && /\b(?:without|sin) (?:notifying|sending updates|avisar|notificar)\b|通知(?:しない|せず)/u.test(text)) return 'unsupported';
  if (/\b(?:never|do not|don't|no quiero|no cambies|no canceles)\b|しないで|やめてください/u.test(text)) return;

  const scope = !single && /\b(?:entire|whole|all|every|toda|todas) (?:the |la |las )?(?:series?|occurrences|instances|sessions|sesiones|ocurrencias|meetings|reuniones)\b|\b(?:series|serie|recurring|recurrente)\b|定期|シリーズ全体|すべての回|全回|全ての予定/u.test(text);
  // Normalize the attendee's response separately from the change verb.
  // An inability to attend is negative even though it contains “attend”.
  const inability = /\b(?:cannot|can't|won't|unable to|will not) (?:make|attend|join|come|be there)|\bno (?:puedo |voy a )?(?:asistir|ir)\b|参加(?:できない|しません)/u.test(text);
  const tentative = /\b(?:tentative(?:ly)?|maybe|provisiona(?:l|lmente)|quiza[s]?|tal vez|might attend|may be able|may attend|might make|not sure|possibly)\b|仮(?:の)?(?:出席|承諾|参加)|仮で|未定|暫定/u.test(text);
  const yes = short?.[1] === 'yes' || short?.[1] === 'si' || !inability && /\b(?:accept|confirm (?:my )?attendance|accepting|(?:i am|i'm) attending|(?:will|i'll) (?:attend|be there|join)|voy a asistir|count me in|acepta(?:r|la)?|(?<!no )asistire|confirmar? (?:mi )?asistencia|si asistire)\b|承諾|(?:出席|参加)(?:で|と|の返事|する|します)|受諾/u.test(text);
  const no = short?.[1] === 'no' || inability || /\b(?:decline|reject|turn down|cannot attend|can't attend|won't attend|declina(?:r)?|rechaza(?:r)?|no asistire|no puedo asistir)\b|辞退|欠席|不参加|断って|断る/u.test(text);
  const recipient = meeting || invitation || single || privateEvent;
  if (recipient && (yes || no || tentative)) {
    if (!response) return 'statement';
    if (scope || (yes && no)) return 'unsupported';
    return no ? 'decline' : tentative ? 'tentativelyAccept' : 'accept';
  }

  const reschedule = acts.has('move') ||
    /\b(?:reschedule|postpone|shift|delay|bring forward|push|move|reprograma(?:r)?|pospon(?:er)?|aplaza(?:r)?|adelanta(?:r)?|retrasa(?:r)?|mueve|mover|cambia(?:r)? (?:la |el )?(?:hora|fecha))\b|延期|早め|遅らせ|ずら|変更|移して|移動|リスケ|振り替え/u.test(text) ||
    (privateEvent && acts.has('edit') && /\b(?:al?|para el) (?:lunes|martes|miercoles|jueves|viernes|sabado|domingo)\b/.test(text)) ||
    (acts.has('edit') && /\b(?:time|hour|date|start|end|hora|fecha|inicio|fin|dia|semana|tarde)\b/u.test(text)) ||
    /(?:時間|日時|開始|終了).*(?:遅く|早く|後ろ|ずら|変え)/u.test(text);
  const cancel = acts.has('delete') ||
    /\b(?:cancel|call off|scrap|take .+ off|cancela(?:r)?|anula(?:r)?|suprime|borra(?:r)?)\b|キャンセル|中止|削除|取消|取り消|消して/u.test(text);
  const invite = !noGuests && /(?:\binvite\s+(?!to\b|from\b|for\b)(?=[a-z]+\s+to\b)|^invite\s|\band invite\b|\b(?:send (?:an? |the )?(?:meeting )?(?:invitations?|invites?)|convoca(?:r)?|invita(?:r)?|enviar? (?:las? |una )?invitacion(?:es)?)\b)|招待(?:状)?(?:を)?(?:[^。!?]{1,32}に)?(?:送|し|する|出して)|案内を送/u.test(text);
  // A named recipient can come between the verb and invitation. An
  // existing invitation or a forwarding request is not a new meeting.
  const issue = acts.has('send') && meeting && invitation && event && !acts.has('forward') &&
    /\b(?:an? (?:new )?meeting invit(?:ation|e)|una (?:nueva )?invitacion)\b/.test(text) &&
    !/\b(?:existing|original|this|that|esta|esa|originales)\b|既存|この招待/.test(text);
  const create = acts.has('create') || issue || invite || block || (scheduling && meeting && invitation) ||
    /\b(?:book|block|bloquea(?:r)?|reserve|arrange|set up|schedule (?:a|an|my|the|our|this|new|weekly)|put .+ on|programa(?:r)?|reserva(?:r|me|nos)?|agenda(?:r|me)? una|pon(?:me)? (?:una |la )?cita|crea(?:r)?)\b|入れて|押さえ|確保|設定し|作成|登録し|予定を立て|予定にし/u.test(text);
  if (!reschedule && !cancel && !create) return;
  if (invitation && !meeting && !create && !privateEvent) return 'unsupported';
  const appointment = privateEvent || noGuests || block ||
    (event && /\b(?:block|bloquea|tiempo|hora|time|work session|work block|focus)\b|時間(?:を|の)?(?:確保|予約|作成)/u.test(text)) || /\b(?:event|evento|block|slot)\b|予定(?!表)|イベント/u.test(text);
  if (cancel || reschedule) {
    // Neither mutation supports changing an entire existing series.
    if (scope || (cancel && reschedule)) return 'unsupported';
    if (meeting && !noGuests) return cancel ? 'cancel' : 'rescheduleMeeting';
    if (appointment) return cancel ? 'deleteAppointment' : 'rescheduleAppointment';
    return 'unsupported';
  }
  if (/\b(?:daily|monthly|yearly|annually|cada dia|cada mes|mensual|diari[ao])\b|毎日|毎月|毎年/u.test(text)) return 'unsupported';
  if (invite || (meeting && !noGuests && !privateEvent)) return 'invite';
  if (appointment || noGuests && event || /\b(?:reserve|book|reserva) (?:an? |un[ao]? )?(?:hour|time|hora|espacio)\b/u.test(text)) return 'appointment';
  return 'unsupported';
}
