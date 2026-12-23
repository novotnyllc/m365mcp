export function localeFor(language?: string | null) {
  const primary = language?.split(/[-,;]/)[0]?.trim().toLowerCase();
  return primary === 'es' || primary === 'ja' ? primary : 'en';
}

const en = (clientName: string) => ({
  appearance: 'Appearance',
  system: 'System',
  light: 'Light',
  dark: 'Dark',
  cancel: 'Cancel',
  checkAccount: `Can’t verify the account? Cancel and start again in ${clientName} to choose the right one.`,
  own: `Continue only if you started this request in ${clientName}.`,
  checkWarning: 'Only continue if you started this check. The local client can use all granted permissions for up to two hours.',
  choose: `Choose permissions to request for ${clientName}`,
  choiceHelp: `Choose the permissions to request for ${clientName}.`,
  empty: 'No access options are available for this account.',
  admin: 'Administrator consent',
  verify: 'Verify permissions in Microsoft Entra',
  instructions: 'Return to the operator who requested consent. Verify the application permissions in Microsoft Entra. This page cannot confirm consent.',
  unavailable: 'Request unavailable',
  invalid: 'This request is no longer valid',
  unsupported: 'We couldn’t verify this app',
  unsupportedHelp: 'The app that sent you here didn’t provide valid connection details. Try again, then contact the app’s developer.',
  outage: 'The service is unavailable',
  invalidHelp: 'The request may have expired, been used already or no longer match your account.',
  outageHelp: 'We couldn’t verify the result. Close this window and return to your client.',
  connect: 'Connect',
  noneHelp: 'Choose at least one permission to connect.',
  recovery: 'Start again in your client.',
});

export type Messages = ReturnType<typeof en>;

const es = (clientName: string): Messages => ({
  appearance: 'Apariencia',
  system: 'Sistema',
  light: 'Claro',
  dark: 'Oscuro',
  cancel: 'Cancelar',
  checkAccount: `¿No reconoces la cuenta? Cancela y vuelve a empezar en ${clientName} para elegir la correcta.`,
  own: `Continúa solo si iniciaste esta solicitud en ${clientName}.`,
  checkWarning: 'Continúa solo si iniciaste esta comprobación. El cliente local podrá usar todos los permisos concedidos durante un máximo de dos horas.',
  choose: `Elige qué permisos solicitar para ${clientName}`,
  choiceHelp: `Elige qué permisos solicitar para ${clientName}.`,
  empty: 'No hay opciones de acceso disponibles para esta cuenta.',
  admin: 'Consentimiento del administrador',
  verify: 'Verifica los permisos en Microsoft Entra',
  instructions: 'Vuelve a contactar con quien solicitó el consentimiento. Verifica los permisos de la aplicación en Microsoft Entra. Esta página no puede confirmar el consentimiento.',
  unavailable: 'Solicitud no disponible',
  invalid: 'Esta solicitud ya no es válida',
  unsupported: 'No pudimos verificar esta aplicación',
  unsupportedHelp: 'La aplicación que te envió aquí no proporcionó datos de conexión válidos. Inténtalo de nuevo y, si persiste, contacta con su desarrollador.',
  outage: 'El servicio no está disponible',
  invalidHelp: 'La solicitud puede haber caducado, haberse usado ya o no corresponder a tu cuenta.',
  outageHelp: 'No pudimos verificar el resultado. Cierra esta ventana y vuelve a tu cliente.',
  connect: 'Conectar',
  noneHelp: 'Elige al menos un permiso para conectar.',
  recovery: 'Vuelve a empezar en tu cliente.',
});

const ja = (clientName: string): Messages => ({
  appearance: '外観',
  system: 'システム',
  light: 'ライト',
  dark: 'ダーク',
  cancel: 'キャンセル',
  checkAccount: `アカウントを確認できない場合はキャンセルし、${clientName} からやり直して正しいアカウントを選んでください。`,
  own: `${clientName} からご自身で要求した場合のみ続行してください。`,
  checkWarning: 'ご自身で接続確認を開始した場合のみ続行してください。ローカルクライアントは、付与されたすべての権限を最長 2 時間利用できます。',
  choose: `${clientName} が要求する権限を選択`,
  choiceHelp: `${clientName} が要求する権限を選択してください。`,
  empty: 'このアカウントで選択できる権限はありません。',
  admin: '管理者の同意',
  verify: 'Microsoft Entra で権限を確認',
  instructions: '同意を依頼した担当者に連絡し、Microsoft Entra でアプリの権限を確認してください。このページでは同意の有無を確認できません。',
  unavailable: '要求を処理できません',
  invalid: 'この要求は無効です',
  unsupported: 'このアプリを確認できません',
  unsupportedHelp: '要求元のアプリから有効な接続情報を取得できませんでした。もう一度試し、解決しない場合はアプリの開発元に連絡してください。',
  outage: 'サービスを利用できません',
  invalidHelp: '要求が期限切れ、使用済み、またはアカウントと一致しない可能性があります。',
  outageHelp: '結果を確認できませんでした。このウィンドウを閉じてクライアントに戻ってください。',
  connect: '接続',
  noneHelp: '接続するには、権限を 1 つ以上選択してください。',
  recovery: 'クライアントからやり直してください。',
});

const catalogs = { en, es, ja };
// Stages without a client never show these client sentences.
export const messages = (language?: string | null, name = '') => catalogs[localeFor(language)](name);
