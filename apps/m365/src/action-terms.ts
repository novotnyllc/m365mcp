const verbs = {
  create: '新設 足して 足したい 加えて 加えたい get_ready leave_ready deja_listo deja_lista dejame_listo dejame_lista alistar preparar 用意 準備 保存して add haz hazme haznos make put put_together draw_up jot insert insertar 挿入し save set_up turn_into crear guardar apuntar incorporar つくっ 草案を 下書きに compose prepare write start agregar añadir hacer redactar preparar escribir 作成 作っ 作り 作る 追加 書いて',
  delete: 'remove get_rid_of clear_out trash drop quitar descartar desaparecer 削除し 取り消す erase eliminate discard borrar eliminar suprimir 削除 消して 消す 取り除',
  rename: 'retitle relabel new_name new_title different_name different_title otro_nombre otro_título nuevo_título denominar 改め リネーム renombrar nuevo_nombre 名前変更 改名',
  edit: '置換 置き換 訂正 substitute sustituir sustituye reemplazar 差し替 modify improve shorter longer polish revise proofread adjust amend tweak expand refine corregir mejorar ajustar cambiar arreglar 推敲 加筆 書き換 直し 手直し 整え update change shorten rewrite reword trim fix correct replace switch set edit editar modificar actualizar corrige acortar revisar reescribir 編集 修正 変更 直す 変え 書き直 短く',
  complete: 'tick_off check_off finish wrap_up cross_off mark_off finalizar acabar 済みに 終え close completar terminar 完了し 完了させ 終了し 終わら',
  check: 'uncheck cross_off tachar チェック外 tick untick mark marcar desmarcar チェックを チェックし チェックする',
  recolor: 'recolour recolorear',
  organize: 'unflag categorize flag classify categorize tag organize categorizar clasificar organizar marcar フラグを 分類する',
  copy: 'duplicate copiar duplicar コピー 複製',
  dismiss: 'dismiss descartar 解除 消去',
  snooze: 'pospon postpone posponer aplazar スヌーズ 延期',
  assign: '付けて apply asignar aplicar 適用 割り当て',
  move: 'refile llevar relocate transfer file_selected file_the_selected archive 移す 移さ 移動さ file_this file_that file_mail file_the_message mover archivar trasladar pasar 移動 移し 仕分け',
  recall: 'deshacer_el_envío undo_sending withdrawal retirada retract recall undo_send pull_back withdraw recuperar 撤回 取り戻 take_back unsend retirar anular 取り消 取消',
  unsubscribe: '配信解除 購読中止 get_me_off take_me_off opt_out unsubscribe stop_receiving darme_de_baja anular_suscripción desuscribir 購読をやめ 配信を止 配信を停止 購読を解除 cancelar_suscripción dar_de_baja darse_de_baja baja 配信停止 登録解除 購読解除',
  send: 'deliver enviar mandar 送信 送っ 送る 送ろ',
  post: 'comentar publish drop_a_message post_a_message put_up share_a_message コメントを残 書い 送信し 投稿を作 announce leave publicar dejar escribir 投稿し 投稿する 掲載 書き込',
  reply: 'respond write_back get_back contestación 返信案 返信を 返事を 返答し answer respond_to responder contestar 返信し 返信する 返事し',
  quote: 'cite citar 引用',
  mention: 'tag tagging mentioning mencionando notify @mencionar mencionar etiquetar メンション',
  react: 'like heart thumbs_up ハート thumbs_up me_gusta me_encanta いいね reaction emoji reaccionar reacción リアクション 反応',
  unreact: 'unlike',
  forward: 'relay reenviar transferir 転送',
  disable: 'turn_off switch_off deactivate desactivar deshabilitar inhabilitar apagar 無効に 無効化 オフに 停止し',
  hide: 'conceal hide_from ocultar esconder 非表示に 隠して 隠す',
  unhide: 'restore restore_visibility bring_back volver_a_mostrar vuelve_a_mostrar mostrar_de_nuevo restaurar 再表示 もう一度表示 表示に戻',
  share: 'compartir 共有し',
  // The calendar parser resolves the target and response polarity.
  // Keep its clause heads available even outside calendar requests.
  calendar: 'draft アーカイブ 変えて schedule arrange programar cancel reschedule accept decline invite cancelar reprogramar aceptar rechazar invitar 中止 承諾 辞退 招待',
};

export function plain(value: string) {
  // Preserve Japanese voicing marks when folding Latin accents.
  return value.normalize('NFKC').toLowerCase().replace(/\p{Script=Latin}+/gu,
    part => part.normalize('NFD').replace(/\p{M}/gu, ''));
}

const commands = Object.entries(verbs).map(([key, terms]) =>
  [key, plain(key === 'calendar' ? terms : key + ' ' + terms).split(' ')] as const);

function inflected(token: string, word: string) {
  if (word.length < 5 || !/[aei]r$/.test(word)) return false;
  const imperative = word.replace(/[ei]r$/, 'e').replace(/ar$/, 'a');
  // Imperatives may carry both indirect and direct object pronouns.
  const stem = token.replace(/(?:(?:se|me|nos)?l[oa]s?|les?|me|nos|s)$/, '');
  return token === imperative || stem === imperative || stem.replace('ue', 'o').replace('ie', 'e') === imperative;
}

// Collect evidence anywhere for the main parser. For a second clause
// require the predicate in command position, not a word in its object.
export function actionsIn(text: string, words: string[], boundary = false) {
  const phrase = '_' + words.join('_') + '_';
  // A clitic can attach to the final infinitive of a verb phrase.
  const bare = boundary ? phrase.replace(/([aei]r)(?:(?:se|me|nos)?l[oa]s?|les?|me|nos)_/gu, '$1_') : phrase;
  const acts = new Set<string>();
  for (const [verb, aliases] of commands) {
    if (!boundary && ['calendar', 'copy', 'dismiss', 'snooze', 'assign'].includes(verb)) continue;
    if (aliases.some(word => {
      if (word.includes('_')) return boundary ? bare.startsWith('_' + word + '_') : phrase.includes('_' + word + '_');
      if (/[^a-z]/.test(word)) {
        if (!boundary) return text.includes(word);
        const index = text.lastIndexOf(word);
        return index !== -1 && /^(?:し?て|で|って|にして|をして)?(?:ください)?$/u.test(text.slice(index + word.length));
      }
      return boundary ? !!words[0] && (words[0] === word || inflected(words[0], word)) :
        words.includes(word) || word.length >= 5 && /[aei]r$/.test(word) && words.some(token => inflected(token, word));
    })) acts.add(verb);
  }
  return acts;
}
