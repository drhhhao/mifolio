import { createI18n, defineStrings, type Lang } from './index'

/**
 * Shared UI strings consumed across every editor app (e.g. shared @mifolio/ui
 * widgets). The `zh` table defines the key set; every other locale shard must
 * satisfy `Record<keyof typeof commonZh, string>` at compile time.
 */
export const commonZh = {
  externalAutoUpdated: '已自动更新',
  externalAiChanged: 'AI 有过改动',
  externalChangeAck: '我知道了',
}

export const commonEn = {
  externalAutoUpdated: 'Auto-updated',
  externalAiChanged: 'AI made changes',
  externalChangeAck: 'Got it',
} satisfies Record<keyof typeof commonZh, string>

export const commonJa = {
  externalAutoUpdated: '自動更新されました',
  externalAiChanged: 'AIが変更しました',
  externalChangeAck: '了解',
} satisfies Record<keyof typeof commonZh, string>

export const commonKo = {
  externalAutoUpdated: '자동 업데이트됨',
  externalAiChanged: 'AI가 변경함',
  externalChangeAck: '확인',
} satisfies Record<keyof typeof commonZh, string>

export const commonFr = {
  externalAutoUpdated: 'Mis à jour automatiquement',
  externalAiChanged: "Modifié par l'IA",
  externalChangeAck: 'Compris',
} satisfies Record<keyof typeof commonZh, string>

export const commonDe = {
  externalAutoUpdated: 'Automatisch aktualisiert',
  externalAiChanged: 'KI hat Änderungen vorgenommen',
  externalChangeAck: 'Verstanden',
} satisfies Record<keyof typeof commonZh, string>

export const commonEs = {
  externalAutoUpdated: 'Actualizado automáticamente',
  externalAiChanged: 'La IA realizó cambios',
  externalChangeAck: 'Entendido',
} satisfies Record<keyof typeof commonZh, string>

export const commonTh = {
  externalAutoUpdated: 'อัปเดตอัตโนมัติแล้ว',
  externalAiChanged: 'AI มีการแก้ไข',
  externalChangeAck: 'เข้าใจแล้ว',
} satisfies Record<keyof typeof commonZh, string>

export const commonId = {
  externalAutoUpdated: 'Diperbarui otomatis',
  externalAiChanged: 'AI melakukan perubahan',
  externalChangeAck: 'Mengerti',
} satisfies Record<keyof typeof commonZh, string>

export const commonRu = {
  externalAutoUpdated: 'Автоматически обновлено',
  externalAiChanged: 'ИИ внёс изменения',
  externalChangeAck: 'Понятно',
} satisfies Record<keyof typeof commonZh, string>

export const commonAr = {
  externalAutoUpdated: 'تم التحديث تلقائيًا',
  externalAiChanged: 'أجرى الذكاء الاصطناعي تعديلات',
  externalChangeAck: 'فهمت',
} satisfies Record<keyof typeof commonZh, string>

export const commonPt = {
  externalAutoUpdated: 'Atualizado automaticamente',
  externalAiChanged: 'A IA fez alterações',
  externalChangeAck: 'Entendi',
} satisfies Record<keyof typeof commonZh, string>

export const commonIt = {
  externalAutoUpdated: 'Aggiornato automaticamente',
  externalAiChanged: "L'IA ha apportato modifiche",
  externalChangeAck: 'Ho capito',
} satisfies Record<keyof typeof commonZh, string>

export const commonPl = {
  externalAutoUpdated: 'Zaktualizowano automatycznie',
  externalAiChanged: 'AI wprowadziło zmiany',
  externalChangeAck: 'Rozumiem',
} satisfies Record<keyof typeof commonZh, string>

export const commonCs = {
  externalAutoUpdated: 'Automaticky aktualizováno',
  externalAiChanged: 'AI provedla změny',
  externalChangeAck: 'Rozumím',
} satisfies Record<keyof typeof commonZh, string>

export const commonNl = {
  externalAutoUpdated: 'Automatisch bijgewerkt',
  externalAiChanged: 'AI heeft wijzigingen aangebracht',
  externalChangeAck: 'Begrepen',
} satisfies Record<keyof typeof commonZh, string>

export const commonMs = {
  externalAutoUpdated: 'Dikemas kini automatik',
  externalAiChanged: 'AI telah membuat perubahan',
  externalChangeAck: 'Faham',
} satisfies Record<keyof typeof commonZh, string>

export const commonHe = {
  externalAutoUpdated: 'עודכן אוטומטית',
  externalAiChanged: 'AI ביצע שינויים',
  externalChangeAck: 'הבנתי',
} satisfies Record<keyof typeof commonZh, string>

export const commonHi = {
  externalAutoUpdated: 'स्वतः अपडेट किया गया',
  externalAiChanged: 'AI ने बदलाव किए हैं',
  externalChangeAck: 'समझ गया',
} satisfies Record<keyof typeof commonZh, string>

export const commonZhTw = {
  externalAutoUpdated: '已自動更新',
  externalAiChanged: 'AI 有過改動',
  externalChangeAck: '我知道了',
} satisfies Record<keyof typeof commonZh, string>

export const commonVi = {
  externalAutoUpdated: 'Đã tự động cập nhật',
  externalAiChanged: 'AI đã chỉnh sửa',
  externalChangeAck: 'Đã hiểu',
} satisfies Record<keyof typeof commonZh, string>

export const commonTr = {
  externalAutoUpdated: 'Otomatik güncellendi',
  externalAiChanged: 'Yapay zeka değişiklik yaptı',
  externalChangeAck: 'Anladım',
} satisfies Record<keyof typeof commonZh, string>

export const commonHu = {
  externalAutoUpdated: 'Automatikusan frissítve',
  externalAiChanged: 'Az AI módosításokat végzett',
  externalChangeAck: 'Értettem',
} satisfies Record<keyof typeof commonZh, string>

export type CommonStringKey = keyof typeof commonZh

export const COMMON_STRINGS = defineStrings({
  zh: commonZh,
  en: commonEn,
  ja: commonJa,
  ko: commonKo,
  fr: commonFr,
  de: commonDe,
  es: commonEs,
  th: commonTh,
  id: commonId,
  ru: commonRu,
  ar: commonAr,
  pt: commonPt,
  it: commonIt,
  pl: commonPl,
  cs: commonCs,
  nl: commonNl,
  ms: commonMs,
  he: commonHe,
  hi: commonHi,
  'zh-TW': commonZhTw,
  vi: commonVi,
  tr: commonTr,
  hu: commonHu,
})

export const tCommon = createI18n(COMMON_STRINGS)

export function getCommonStrings(lang: Lang): Record<CommonStringKey, string> {
  return COMMON_STRINGS[lang] ?? COMMON_STRINGS.en
}
