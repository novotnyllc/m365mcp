import { defineRead } from "../contracts.ts";
import { mailDeltaSpecs } from "../mail-delta.ts";

const [folders, messages, notes] = mailDeltaSpecs();
const guidance = " Use cursor for more pages and deltaCursor for the next round. Match markers only within that chain, which expires within ten minutes.";

export const mailDeltaReads = Object.freeze([
  defineRead({
    ...folders, source: "Outlook", example: {},
    label: { en: "Track changes to my mail folders", es: "Seguir cambios en mis carpetas de correo", ja: "自分のメールフォルダーの変更を追跡" },
    description: "List folder names, parent relationships and removals since the previous round." + guidance,
    terms: "folders changes delta renamed tracking cambios carpetas seguimiento メールフォルダー 変更 追跡",
  }),
  defineRead({
    ...messages, source: "Outlook", example: { folderId: "folder", limit: 5 },
    label: { en: "Track message changes in one folder", es: "Seguir cambios en los mensajes de una carpeta", ja: "フォルダー内のメッセージの変更を追跡" },
    description: "List changed subjects, read and draft status in one folder. A removal may mean a move to another folder." + guidance,
    terms: "mail message delta change tracking read status removed moved correo cambios seguimiento mensajes estado メール 移動 変更 追跡",
  }),
  defineRead({
    ...notes, source: "Outlook", example: { limit: 5 },
    label: { en: "Track changes to my Outlook notes", es: "Seguir cambios en mis notas de Outlook", ja: "自分の Outlook メモの変更を追跡" },
    description: "List Outlook note titles, modification dates and removals since the previous round." + guidance,
    terms: "sticky notes outlook delta changes tracking notas adhesivas cambios seguimiento Outlook メモ 変更 追跡",
  }),
]);
