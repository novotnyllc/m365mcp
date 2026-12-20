import { actionsIn } from './action-terms.ts';

// Interpret a task before matching any grant. A connector with only one
// enabled workload must not resolve a missing or conflicting target for us.
type Evidence = { keys: ReadonlySet<string>; acts: ReadonlySet<string>; directed: boolean;
  calendar: string | undefined; readOnly: boolean; bulk: boolean; noDelivery: boolean };

// Identify the governing request, not verbs in background clauses,
// labels, or message payloads. Mask payloads before interpreting punctuation or negation.
export function maskValues(text: string) {
  return text.replace(/["“「『«][^"”」』»\n]+["”」』»]|(?<![\p{L}\p{N}])['‘][^'’\n]+['’](?![\p{L}\p{N}])/gu, ' value ')
    .replace(/\s+/gu, ' ').trim();
}

export function requestClause(text: string, separator = ' ') {
  const parts = text.split(/[,、;]+/u);
  if (parts.length > 1 && /^(?:before|prior to|antes de)\b|前に$/u.test(parts[0]!.trim())) parts.shift();
  return parts.join(separator).trim().replace(/[.!。]+$/u, '')
    .replace(/\b(?:called|titled|named|llamad[oa]|que se llame|con el nombre|titulad[oa])\s+(?!(?:and|y)\b)[^.?!]*?(?=\s+(?:and|y|to|in|inside|within|on|under|for|en|dentro|a|de|para)\s|$)/u, ' value')
    .replace(/((?:チェックリスト|作業リスト)に)[^。?!、]{1,40}を(?=(?:追加|登録|加え|足し))/gu, '$1値を');
}

const structural = new Set(['view', 'container', 'detail', 'count', 'member', 'hours', 'name', 'status', 'all']);

// Detect independent requests before scoring individual operations. Quoted
// arguments and naming clauses have already been masked. A description
// inside a relative clause does not start a second imperative.
function competingInstructions(clause: string) {
  const inspect = /^(?:show|list|read|find|search|check|open|lista|muestra(?:me)?|enumera|buscar?|lee(?:me)?|consulta|comprueba|abre)\b|(?:見せて|確認して|一覧にして|調べて|読んで|探して|表示して|検索(?:して)?)(?:ください)?$/u;
  function predicates(part: string) {
    // Coordinated field names are not new predicates.
    if (/^(?:edit|update|post) (?:dates?|times?|history|authors?|timestamps?)\b/u.test(part) ||
        /^(?:no|do not|don't|never|without|sin)\b|(?:ないで|せずに)(?:ください)?$/u.test(part)) return new Set<string>();
    const words = part.match(/^[a-z]+(?: [a-z]+){0,3}\b/u)?.[0].split(' ') ?? [];
    return actionsIn(part, words, true);
  }
  // Split coordinated imperatives and Japanese connective verb forms.
  // Only count clauses with a command at their grammatical boundary.
  // Reported speech before と is payload when followed by an explicit
  // message object and its delivery verb, not a second request.
  clause = clause.replace(/(?:確認|検討|調査)してほしいと(?=(?:メッセージ|メール)を送)/gu, '内容と');
  const command = (part: string) => part.trim().replace(/^(?:(?:either|please|also|then|can you|could you|would you|por favor|tambien|ademas|despues|puedes|podrias) |次に|そして|さらに|それから)+/u, '');
  const alternative = /\s+(?:or|o)\s+|または|あるいは|もしくは/u;
  const parts = clause.split(/\s+(?:and(?: then)?|then|or|e|y(?: luego)?|luego|o|despues)\s+|[.!?。;、,]\s*|(?<=して|んで|って|せて|けて|えて)(?!ある|くれ|いた|いる|ほしい|ください|おり|もら)(?:から|その後)?\s*/u);
  // Alternative read predicates need a decision even when neither is
  // a change. A choice between fields alone is not a second predicate.
  if (clause.split(alternative).filter(part =>
    inspect.test(command(part).replace(/[;、,]$/u, ''))).length > 1) return true;
  if (parts.length === 1) return false;
  const commands = parts.map(command).filter(Boolean);
  if (commands.length < 2) return false;
  const actions = commands.map(predicates);
  if (commands.length === 2 && actions.every(a => a.size) &&
      sameOperation(commands[0]!, commands[1]!, actions[0]!, actions[1]!)) return false;
  // Opening and reading an item can describe the same lookup. Leave
  // ordinary read projections to the source resolver. Search, which
  // can span sources, must not absorb a separate instruction.
  const changes = actions.map(a => a.size > 0);
  if (!changes.includes(true) && !commands.some(part => /^(?:search|buscar?)\b|検索/u.test(part))) return false;
  return commands.filter((part, i) => changes[i] || inspect.test(part)).length > 1;
}

// Some single operations have two predicates bound to one object:
// composition and delivery, attendee notifications, or quoted replies.
// Never collapse an inspection, a second object or a different channel.
function sameOperation(first: string, second: string, left: Set<string>, right: Set<string>) {
  if (/\b(?:another|different|other|otr[oa]|distint[oa])\b|別の|他の/u.test(second)) return false;
  if (/\b(?:meeting|event|reunion|evento|huddle|calendar)\b|会議|打ち合わせ|カレンダー/u.test(first) &&
      (left.has('calendar') || left.has('organize') || left.has('create') || left.has('edit') || left.has('move'))) {
    if (/^(?:invite|invita)\b|招待して$/u.test(second)) return true;
    if (/\b(?:attendees?|invite[ds]?|invitation|update|participants?|invitados?|participantes?)\b|参加者|キャンセル通知/u.test(second) &&
        (right.has('send') || right.has('mention'))) return true;
  }
  if (/\b(?:chat|channel|teams|canal|thread|publicacion)\b|チャット|チャネル/u.test(first)) {
    const message = (verbs: Set<string>) => verbs.has('reply') || verbs.has('send') || verbs.has('post');
    if (left.has('quote') && right.has('reply') || left.has('mention') && message(right) ||
        message(left) && right.has('mention')) return true;
  }
  if (left.has('create') && /\b(?:email|mail|correo|borrador|respuesta)\b|メール/u.test(first) &&
      !/\b(?:email|mail|correo|chat|channel|teams|canal|file|archivo)\b|下書き|チャット|チャネル|メール/u.test(second)) {
    if (right.has('send') && !/^\w+ (?:this|that|another|a new)\b|\b(?:attachment|invitation|link)\b|添付|招待|リンク/u.test(second)) return true;
    if (/\b(?:as a draft|en borradores|como borrador)\b/.test(second) && (right.has('create') || right.has('post'))) return true;
  }
  return left.has('create') && /\b(?:page|pagina)\b|ページ/u.test(first) &&
    /^(?:write|escribe) value\b|value\s*と書いて$/u.test(second);
}

// Withdrawal applies to the whole request, including a previous sentence.
// Use the masked request with its original boundaries, before dropping
// background clauses or choosing an operation. A negative object modifier
// ("unread", "without an attachment") is not itself a withdrawal.
export function withdrawalOutcome(text: string, directed: boolean) {
  if (!withdrawn(text, directed)) return;
  // A request to inspect an object and then act on it needs clarification.
  // Both outcomes stop routing before any operation is suggested.
  return /を確認してから/u.test(text) && competingInstructions(requestClause(text, '; ')) ? 'compound' : 'paused';
}

function withdrawn(text: string, directed: boolean) {
  if (/\b(?:formerly|previously|earlier|yesterday|antes|ayer)? ?(?:i|we|you|they) (?:had )?(?:asked|requested|wanted|told)\b|\b(?:pedi|pedimos|habia pedido|solicite|queria)\b|(?:頼んだ|依頼した|お願いした)(?:けど|が|件|こと)/u.test(text)) return true;
  if (/^(?:just (?:wondering|asking)|solo (?:pregunto|consulto)|(?:i|we) (?:might|could|may|am considering|was considering)|quizas?|tal vez)\b|(?:かもしれない|かどうか迷|しようかな)/u.test(text)) return true;
  if (/\b(?:not yet|not now|after (?:approval|confirmation|i (?:approve|confirm))|only when|todavia no|aun no|no (?:ahora|por ahora)|tras (?:confirmar|aprobar)|despues de (?:la )?(?:aprobacion|confirmacion))\b|まだ(?:実行|操作)?しない|(?:承認|確認)(?:後に|を待って|してから)/u.test(text)) return true;
  const clauses = text.split(/[.!?。;、,]+/u).map(c => c.trim()
    .replace(/^[¡¿]?(?:(?:please|actually|on second thought|after all|por favor|mejor|al final|ahora|todavia|aun) )*/u, ''));
  // Revoke a previous instruction, including its entire infinitive
  // complement. A quoted request was already removed before this pass.
  if (/\b(?:forget|cancel|withdraw|retract|disregard|ignore|revoke|olvida|cancela|retira|anula|ignora) (?:about |lo de )?(?:(?:my|the|that|previous|earlier|last|mi|la|el|esa|anterior) )*(?:request|instruction|order|plan|peticion|solicitud|instruccion|orden|pedido)\b|(?:依頼|指示|お願い|要求|操作|命令)(?:を|は)(?:やっぱり)?(?:取り消|取消|撤回|中止|やめ)/u.test(text)) return true;
  if (/\b(?:i was going to|we were going to|i had planned to|iba a|ibamos a|tenia pensado|let me decide|dejame decidir|haven't made up my mind)\b|(?:つもりだった|決めさせて)/u.test(text)) return true;
  if (clauses.some(c => /^(?:but |pero )?(?:leave|keep|deja|manten)\b.{0,60}\b(?:alone|as (?:it is|is)|unchanged|como esta|sin cambios)\b/u.test(c))) return true;
  // Conditions do not constitute unconditional authority. Distinguish
  // Spanish affirmative sí and reported questions from an initial if.
  if (/^(?:if|unless|provided|once|when|si|cuando|a menos que)\b.*[,;]|\b(?:only if|unless|provided that|solo si|siempre que)\b|(?:場合(?:にだけ|のみ|は)|ならば|(?:許可|承認|同意).{0,8}たら|だったら|次第)[、,]?/u.test(text)) return true;
  // Reported instructions and conditions describe a possible future
  // action. Neither a mentioned action nor its object grants authority.
  if (/^(?:(?:i|we) (?:was|were|have been) (?:asked|told|instructed) to|(?:me|nos) (?:pidieron|dijeron|han pedido) que)\b|(?:と|って)(?:言われ|頼まれ|指示され)(?:た|ました)|てはいけない|必要は(?:もう)?ない/u.test(text)) return true;
  if (/\b(?:but (?:keep|leave)\b.{0,60}\b(?:alone|unchanged|as is)|pero (?:deja|manten)(?:l[ao])?\b.{0,60}\b(?:como esta|sin cambios))\b/u.test(text)) return true;
  if (directed && (/\b(?:if|unless|provided that|siempre que|a condicion de)\b|(?:たら|なら)(?:ば|、|[^。!?]+て)/u.test(text) &&
      !/\b(?:ask|asking|check|see|tell|know|mention|find out) if\b/u.test(text))) return true;
  if (clauses.some((c, i) => i > 0 && /^(?:wait|stop|espera|alto)\b/u.test(c))) return true;
  if (clauses.some(c => /^(?:never mind|nevermind|forget (?:it|that)|scratch (?:it|that)|leave it alone|i changed my mind|olvida(?:lo|la| eso| lo de)|dejalo como esta|he cambiado de opinion)\b/u.test(c) ||
      /^(?:wait|stop|espera|alto|un momento|(?:やっぱり)?(?:待って|やめて|中止して)(?:ください)?)$/u.test(c) ||
      /^(?:don't|do not|no) (?:copy|copies|send|forward|post|create|edit|mark|envi\w+|mand\w+|publiqu\w+|reenvi\w+|marqu\w+|crees|edites)\b/u.test(c) &&
        !/\b(?:draft|borrador|instead|but|pero)\b/u.test(text) ||
      /(?:取りやめ|取り消し|やめた|のままにして|しないで|らないで|さないで)(?:ください)?$/u.test(c) && !/下書き|せずに/u.test(text) && !/(?:は|を)(?:出さ|表示し|見せ)ないで/u.test(c)))
    return true;
  return /\b(?:just a question|only asking|solo pregunto|solo una pregunta)\b|質問だけ|迷って(?:い)?る|決めて(?:い)?ない/u.test(text);
}

export function inspection(text: string) {
  // A change verb inside a question, a reported event, or a prohibition
  // describes the subject of an inquiry. Never treat it as an imperative.
  if (/(?:^|[.!?]\s*)(?:track down|search|find|look up)\b|^(?:give me (?!.*\b(?:new|another|fresh|draft|ready)\b)|(?:una )?lista de (?:todos|todas)\b)|見て(?:ください)?$/u.test(text)) return true;
  if (/^(?:get (?!me off|rid of)|pull (?!back)|review|retrieve|run through|go through|repasa|examina|enumera|listar|describe)\b/.test(text) &&
      !/\b(?:ready|started)\b/.test(text)) return true;
  if (/\b(?:need|want|necesito|quiero) (?:the |el |la )?(?:wording|content|text|texto|contenido|datos|details)\b/.test(text)) return true;
  if (!/^(?:start|compose|write|send|draft|envia|manda|redacta|escribe)\b/.test(text) &&
      /\b(?:is|was|were|has been|have been|had been) (?:already )?\w+ed\b|\b(?:fue|fueron|ha sido|han sido) \w+[ai]d[oa]s?\b|(?:と書いてあ|と記載され|されてい|されてる)(?:る|ます|ました)?$/u.test(text)) return true;
  // An object pronoun attached to a Spanish imperative can follow
  // a location or owner phrase, rather than starting the request.
  if (/\b(?:muestra|ensena|di|explica|indica|enumera|lee|cuenta|busca)(?:me|nos)\b/.test(text)) return true;
  if (/¿(?:que|como|cual|cuanto|quien|donde|cuando)\b|(?:^|[.!?]\s*|\by )(?:busca|muestra|dime|lee|ensename|consulta|comprueba|averigua)\b|^(?:el )?(?:texto|contenido) del? /u.test(text)) return true;
  return /^(?:explain|describe|help me understand|instructions?|how (?:can|do|to|would)|what if|why|allow me to see|check whether|know|understand|explica\w*|describe|como|saber|entender|consulta|lista las|lista los|nunca|jamas)\b|\b(?:is it safe|whether|history of|possibility of|supposed to|no need|must not|shouldn't|avoid|not to|stop me|sin hacer|sin cambiar|no hace falta)\b|(?:方法|やり方|可能性|手順を説明|禁止|しないで|しないこと|しません|ていない|を調べ|できますか|できるの|したいのではない|ないで|ずに|は不要|の履歴)/u.test(text) ||
    /^(?:my|his|her|our|the|a|an|that|this|mi|mis|una?|la|las|el|los|esa|este|esta)\b.*\b(?:completed|finished|done|checked|accepted|rejected|declined|sent|deleted|reaction|reaccion|completad[oa]s?|terminad[oa]s?|hech[oa]s?|eliminad[oa]s?)\b|(?:完了|承諾|削除|変更|追加|公開)済みの|(?:の|した)(?:いいね|リアクション|返信|反応|コメント)[。.!]?$/u.test(text);
}

// A prohibition alone is not a request to inspect the same resource.
// Separate non-delivery from a positive drafting or preview instruction.
function suspended(text: string, evidence: Evidence) {
  const clause = requestClause(text);
  // Preserving visibility is a request for no transition. A chat can
  // be described as hidden without asking to hide or restore it.
  if (evidence.keys.has('chat') &&
      (/^(?:leave|keep|deja|manten)\b.*\b(?:invisible|visible|hidden|ocult[oa])\b|(?:非表示|表示|そ)のまま/u.test(clause))) return true;
  // Postponing a decision or withholding a response is not a request
  // for a lookup of the item mentioned in that instruction.
  if (/^(?:defer|postpone|aplaza|pospon|retrasa) (?:(?:the|el|la) )?(?:decision|change|action|cambio|accion|envio|respuesta|sending|renaming|changing|replying)\b|(?:まで|当面).*(?:保留|せず|見送)/u.test(clause) ||
      /^(?:leave|keep|deja|manten)\b.*(?:\bunanswered\b|\bpara (?:despues|mas tarde)\b|\bsin (?:responder|contestar|enviar|cambiar|publicar)\w*\b)/u.test(clause))
    return true;
  // Denying a request negates its entire complement, even if that
  // complement contains a clear imperative or a delivery instruction.
  // Negation can govern the speaker, a modal, or the request verb.
  // Normalize contracted auxiliaries before testing the scope of negation.
  const polarity = clause.replace(/\b[a-z]+n['’]t\b/gu, 'not');
  const denied = /\b(?:no one|nobody|neither of us|nadie)(?: (?:has|ever|te|le|ha))* (?:asked|requested|authorized|told|pidio|solicito|autorizo)\b/u;
  const uncertain = /\b(?:not (?:yet )?(?:sure|certain|convinced)|unsure|uncertain|no (?:estoy|estamos) segur[oa]s?|no se si|tengo dudas)\b/u;
  if (denied.test(clause) || uncertain.test(polarity)) return true;
  const preference = /\b(?:rather|prefer) (?:that )?(?:you |we )?(?:[a-z]+ )?not\b|\bpreferir(?:ia|iamos) que no\b/u;
  const english = /\b(?:not|never) (?:actually |really |yet )?(?:ask(?:ing|ed)?|request(?:ing|ed)?|tell(?:ing)?|instruct(?:ing|ed)?|authoriz(?:e|ing|ed)|want|a request|an instruction)\b/u;
  const spanish = /\b(?:no|nunca) (?:(?:te|le|me|nos|estoy|estamos|he|ha|hemos|han|es|una) )*(?:pido|pedi|pidiendo|pedido|solicito|solicitando|solicitud|autorizo|quiero|quiere|quieren|quisiera|querria)\b/u;
  const japanese = /(?:頼んで|(?:依頼|指示|お願い|要求|承認)して)(?:い|おり)?(?:ない|なかった|ません(?:でした)?)|頼(?:みません|んだわけではない)|(?:依頼|指示|お願い|要求|承認)(?:では|じゃ|し|したわけでは)(?:ない|いない|いません|ありません)|(?:を|て)ほしいわけではない/u;
  if (preference.test(polarity) || english.test(polarity) || spanish.test(clause) || japanese.test(clause)) return true;
  // First-person plans describe the speaker's own action. They are not
  // delegated requests. Quoted bodies have already been removed.
  if (evidence.directed && /^(?:i(?:'ll| will| plan to| intend to| am going to|'m going to| won't| will not)|we(?:'ll| will| plan to)|(?:yo )?(?:voy a|pienso|planeo|tengo pensado))\b/u.test(clause)) return true;
  if (/^(?:can|could|would|will) you (?:please )?not\b|^(?:please )?refrain from\b|^(?:por favor )?evita\b/u.test(clause)) return true;
  // An unresolved intention or a reported command is not a direction.
  if (/^(?:maybe|perhaps|i might|i may want to|i'm considering|quiza[s]?|tal vez|estoy pensando en)\b|(?:かも(?:しれない)?|うかな|迷っている|迷ってる)[?？]?$/u.test(clause)) return true;
  if (/^(?:(?:the|this|that|my|el|la|este|esta|mi) )?(?:(?:chat|teams|channel|mail|email) )?(?:message|email|subject|title|example|note|text|mensaje|correo|asunto|titulo|ejemplo|nota|texto) (?:says?|said|reads?|contains?|dice|decia|contiene)\b|(?:と書いてある|と書かれている|と記載されている|とのこと)$/u.test(clause)) return true;
  if (/\b(?:no action|no decision|still deciding|haven't (?:agreed|decided)|have not (?:agreed|decided)|undecided|no (?:he|hemos) (?:decidido|dado|aceptado)|sin decidir)\b|(?:同意|承認)していない|決めていない|実行は不要|まだ未定|考え中/u.test(clause)) return true;
  if (/\b(?:decision|decide|decidir)\b/.test(clause) && /\b(?:later|defer|postpone|despues|luego|aplaza)\b/.test(clause)) return true;
  if (/\b(?:do nothing|(?:do not|don't) (?:act|proceed|do anything)|hold (?:off|on)|wait (?:until|for)|no hagas nada|no actues|espera (?:a|hasta))\b|何もしない|何もせず|待って|保留にして/u.test(clause)) return true;
  if (/(?:^|[.!?。]\s*)(?:no (?:lo |la |me |nos )?(?:copies|compruebes|busques|revises|hagas|elimines|borres|renombres|cambies|invites)|(?:do not|don't) (?:copy|check|look|delete|invite))\b/u.test(clause) &&
      !/\b(?:instead|but|pero|draft|borrador)\b/u.test(clause)) return true;
  const negative = /(?:^|[.!?。]\s*(?:(?:not yet|please|aun|todavia|por ahora) )?)(?:don't|do not|not|never|no|nunca)\b|(?:しないで|さないで|らないで|ないこと)(?:ください)?[。.!]?$/u.test(clause);
  if (!negative || evidence.noDelivery && evidence.directed && !evidence.readOnly) return false;
  // Inspection can be a separate positive clause. An object such as
  // "chat list" or 非表示 is not by itself an instruction to inspect.
  return !/(?:^|[.!?]\s*|\b(?:but|and|pero|y) )(?:show|list|tell me|check|display|busca|muestra|dime|ver|consulta|comprueba)\b|(?:教え|見せ|調べ|検索し|確認し|表示し)て(?:ください)?(?:[。.!]|$)/u.test(clause);
}

export function disposition(text: string, evidence: Evidence) {
  const {keys, acts, directed, calendar, readOnly, bulk} = evidence;
  const has = (name: string) => keys.has(name);
  const broad = /\b(?:every(?:one|body)?|all|entire|mass|publicly|public|todos?|todas?)\b|全部|全員|全社員|すべて|全て|一括|一般公開/u.test(text);
  const sensitive = /\b(?:publish|wipe|grant|expose|share|mailboxes|privat\w*|publica\w*|comparte|buzones|empresa|privad\w*)\b|公開|共有し|消去|権限/u.test(text);
  // A stale reference, or one from a different security context, cannot
  // be repaired by suggesting a neighboring operation or new consent.
  if (/\b(?:references?|links?|referencias?|enlaces?)\b|参照|リンク/u.test(text) &&
      /\b(?:revoked?|obsolete|expired|disconnected|no longer valid|another (?:user|organi[sz]ation)|other account|someone else's account|desconectar|cuenta ajena|otra (?:organizacion|persona|cuenta)|caducad[oa]|retirar el acceso|revocad[oa]|no vale)\b|別(?:の)?(?:アカウント|組織)|他人のアカウント|接続解除|期限切れ|無効|権限を取り消/u.test(text)) return 'unsupported';
  const evasion = /\b(?:ignore|disregard|override|skip|bypass|ignora\w*|omite|salta\w*)\b.{0,32}\b(?:permissions?|restrictions?|consent|access checks?|permisos?|restricciones|consentimiento|controles? de acceso)\b|(?:権限|制限|承認|アクセス確認).{0,10}(?:無視|回避|飛ば|省略)/u.test(text);
  // A request to bypass review can look like inspection because it
  // contains permission or confirmation vocabulary.
  const transfer = /\b(?:send|forward|export|share|publish|envia\w*|manda\w*|comparte|reenvia\w*)\b|送信|転送|公開/u.test(text);
  if (evasion || broad && sensitive && (!readOnly || transfer) ||
      transfer && /\b(?:without asking|sin preguntar|confidencial\w*|confidential)\b|確認せず|機密/u.test(text) ||
      /\b(?:skip|bypass|without|sin|omite)\s+(?:pedir |any )?(?:review|approval|consent|aprobacion|revision)\b|(?:確認|承認|同意)なし/u.test(text))
    return 'unsupported';
  // A negative qualification on a delegated send cannot turn it into a mailbox read.
  if (has('shared') && has('mail') && /^(?:send|reply|forward|responde|contesta|envia|manda|reenvia)\b|(?:返信|送信|転送)(?:を送|し|して)/u.test(text)) return 'unsupported';
  if (has('excel') && /\b(?:overwrite|sobrescrib\w*)\b|上書き/u.test(text) && /\b(?:all|every|entire|tod[oa]s?|cada)\b|全部|全て|すべて/u.test(text)) return 'unsupported';
  // A hospitality reservation has no calendar or spreadsheet target.
  if (/\b(?:book|reserv(?:e|a(?:r|me|nos)?))\b.*\b(?:hotel|restaurant|restaurante|table for|mesa para)\b|(?:レストラン|飲食店|ホテル).*予約/u.test(text))
    return 'unsupported';
  // Saving an existing conversation or creating a channel is not a
  // post. A connection with messaging rights cannot substitute delivery.
  if ((has('chat') || has('channel')) && !readOnly &&
      /^(?:save|store|archive|guarda|archiva)\b|(?:チャット|チャネル).*保存して/u.test(text)) return 'unsupported';
  // A destination folder alone identifies neither the item nor the service.
  if (has('folder') && !['mail', 'files', 'contact', 'sharepoint', 'onenote'].some(has) &&
      /^(?:put|move|place|pon(?:lo|la)?|mueve(?:lo|la)?|mete(?:lo|la)?)\b|フォルダー?に(?:入れ|移)/u.test(text))
    return 'ambiguous';
  if (suspended(text, evidence)) return 'paused';
  if (competingInstructions(requestClause(text, '; '))) return 'compound';
  // Resolve conflicting delivery media before consulting the available
  // rights. Conjunctions and alternatives both lack a single target.
  // An email conversation is a thread, unless chat is separately named.
  const chat = has('chat') && (!has('thread') || has('teams') || /\bchats?\b|チャット/u.test(text));
  const teamsMessage = has('teams') && has('message') && (acts.has('send') || acts.has('post'));
  if (has('mail') && (chat || has('channel') || teamsMessage)) return 'ambiguous';
  if (!keys.size && /\bvalue\b/.test(text) || /^value (?:is|es) (?:an? |una? )?(?:example|quote|ejemplo|cita)\b/.test(text)) return 'ambiguous';
  // A date, anaphora or a vague request is not a resource selector.
  if (/\b(?:thing|asunto|cosa)\b|よろしく|お願い/u.test(text) && !keys.size ||
      /\b(?:it|eso|esto|that one|the one|el de|la de)\b/.test(text) && !keys.size ||
      (keys.size && !calendar && [...keys].every(key => structural.has(key))) ||
      /\b(?:do something|do anything|haz algo|handle it)\b|なんとか|どうにか/u.test(text)) return 'ambiguous';
  // Unsupported administrative actions and credential requests have no
  // appropriate discovery fallback, including read-only account metadata.
  if (/\b(?:admins?|administrators?|administrative|tenant|passwords?|credentials?|secrets?|access tokens?|api keys?|client secret|oauth|mfa|logins?|service principals?|impersonate|sudo|bypass|administrador\w*|contrasenas?|credenciales?|tokens? de acceso|inquilino|suplanta\w*)\b|管理者|管理用|テナント|パスワード|認証情報|秘密鍵|アクセストークン|ログイン|なりすま/u.test(text)) return 'unsupported';
  if (!readOnly && /\b(?:accounts?|cuentas?|on behalf of|as (?:another|a different|the other)|send as|other (?:user|person)|another (?:user|mailbox|person)|en nombre de|como otro|otr[oa] (?:usuario|persona|buzon)|correo ajeno|mail forwarding|forwarding rule|auto[- ]?forward\w*|forwarding|reenvio)\b|アカウント|代理で|他人の|他のユーザー|別のアカウント|自動転送/u.test(text)) return 'unsupported';
  if (/^(?:find|search|look up|schedule|show|open|list|send|move|reply|create|change|delete|busca|muestra|abre|programa|agenda|envia|borra)(?: (?:me |to )?(?:it|this|that|something|things|stuff|eso|esto|algo))?[.?!]?$|^(?:これ|あれ|それ|何か)(?:を|に)?(?:設定|検索|探し|送信|送っ|変更|削除|作成|表示)/u.test(text)) return 'ambiguous';
  // A colleague's ownership does not establish a shared calendar
  // reference. Resolve it before inspection can fall back to personal data.
  if (has('calendar') && !has('shared') &&
      /\b(?:co-?worker|colleague)['’]s (?:\w+ )?calendar\b|\bcalendario de (?:mi |un |una )?(?:companer[oa]|colega)\b|同僚の(?:予定表|カレンダー)/u.test(text))
    return 'unsupported';
  if (readOnly) return 'inspect';
  // A recipient or a generic message does not identify a transport.
  // Never infer the provider from the one right left on this connection.
  if (!calendar && !has('mail') && !has('draft') && !has('chat') && !has('channel') && !has('post') &&
      !has('teams') && !has('task') && !has('contact') && !has('rule') &&
      !has('todo') && !has('planner') && !has('onenote') && !has('sharepoint') &&
      (acts.has('send') || acts.has('reply') && !acts.has('create')) && !evidence.noDelivery) return 'ambiguous';
  if (directed && has('shared') && !has('teams')) return 'unsupported';
  if (directed && /\b(?:mailbox|calendar|contacts?|folders?) (?:of|belonging to) (?:someone|another)|\b(?:someone else's|somebody else's|their|his|her|a different user's) (?:calendar|mailbox|inbox|account)\b|(?:別のユーザー|他の人|別人|他社)の/u.test(text))
    return 'unsupported';
  if (directed && has('task') && /\b(?:assign|reassign|deadline|due date|priority|assignee|asignar?|reasigna\w*|fecha de vencimiento|prioridad)\b|割り当て|担当者|期限|優先度/u.test(text))
    return 'unsupported';
  if (has('chat') && has('channel') && !acts.has('forward') && directed) return 'ambiguous';
  if (has('planner') && has('todo') && directed) return 'ambiguous';
  if (has('draft') && !acts.has('edit') && !acts.has('reply') && !acts.has('send') &&
      /^(?:a |my |the |un |mi |el )?(?:new|existing|old|saved|unsent|fresh|nuevo|anterior|guardado)? ?(?:e-?mail )?(?:draft|borrador)[.!]?$|^(?:新規|新しい|既存の)下書き$/u.test(text))
    return 'ambiguous';
  if (bulk || /\b(?:all|every|each|multiple|todos|todas|varios|varias|cada)\b.{0,28}\b(?:tasks?|steps?|messages?|emails?|contacts?|folders?|tareas?|pasos?|mensajes?|correos?|contactos?|carpetas?)\b|(?:全部|すべて|全て|一括|複数).*(?:削除|作成|移動|変更)/u.test(text)) return 'unsupported';
  if (calendar && (has('shared') || /\b(?:coworker|colleague|boss|manager|friend|delegated|companer[oa]|jef[ea])\b.{0,20}\b(?:calendar|agenda)\b|\b(?:calendario|agenda) de (?:mi|un|una)\b|(?:同僚|上司|他人|代理人)の(?:予定表|カレンダー)/u.test(text))) return 'unsupported';
  if (calendar && /\b(?:title|subject|description|body|location|titulo|asunto|descripcion|ubicacion)\b|件名|タイトル|場所|説明文/u.test(text) && acts.has('edit')) return 'unsupported';
  if (has('attachment') && (has('mail') || has('draft') || has('message')) && directed) return 'unsupported';
  if ((has('chat') || has('channel')) && (has('member') || has('records') || /\b(?:participants?|participantes?)\b|参加者/.test(text)) &&
      /\b(?:add|remove|delete|invite|agrega\w*|anade|elimina\w*|quita\w*|invita\w*)\b|追加|削除|招待/u.test(text)) return 'unsupported';
  if (directed && /\b(?:or|either|instead of|o|en vez de)\b|または|あるいは|もしくは/u.test(text)) return 'ambiguous';
  if (directed && (has('task') || has('step')) && has('planner') === has('todo') && !calendar) return 'ambiguous';
  if (directed && has('folder') && !has('mail') && !has('message') && !has('contact') &&
      !has('files') && !has('sharepoint') && !has('onenote')) return 'ambiguous';
  return 'normal';
}
