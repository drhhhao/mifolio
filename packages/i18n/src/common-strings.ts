import { createI18n, defineStrings, type Lang } from './index'

/**
 * Shared UI strings consumed across every editor app (e.g. shared @genoffice/ui
 * widgets). The `zh` table defines the key set; every other locale shard must
 * satisfy `Record<keyof typeof commonZh, string>` at compile time.
 */
export const commonZh = {
  externalAutoUpdated: '已自动更新',
}

export const commonEn = {
  externalAutoUpdated: 'Auto-updated',
} satisfies Record<keyof typeof commonZh, string>

export const commonJa = {
  externalAutoUpdated: '自動更新されました',
} satisfies Record<keyof typeof commonZh, string>

export const commonKo = {
  externalAutoUpdated: '자동 업데이트됨',
} satisfies Record<keyof typeof commonZh, string>

export const commonFr = {
  externalAutoUpdated: 'Mis à jour automatiquement',
} satisfies Record<keyof typeof commonZh, string>

export const commonDe = {
  externalAutoUpdated: 'Automatisch aktualisiert',
} satisfies Record<keyof typeof commonZh, string>

export const commonEs = {
  externalAutoUpdated: 'Actualizado automáticamente',
} satisfies Record<keyof typeof commonZh, string>

export const commonTh = {
  externalAutoUpdated: 'อัปเดตอัตโนมัติแล้ว',
} satisfies Record<keyof typeof commonZh, string>

export const commonId = {
  externalAutoUpdated: 'Diperbarui otomatis',
} satisfies Record<keyof typeof commonZh, string>

export const commonRu = {
  externalAutoUpdated: 'Автоматически обновлено',
} satisfies Record<keyof typeof commonZh, string>

export const commonAr = {
  externalAutoUpdated: 'تم التحديث تلقائيًا',
} satisfies Record<keyof typeof commonZh, string>

export const commonPt = {
  externalAutoUpdated: 'Atualizado automaticamente',
} satisfies Record<keyof typeof commonZh, string>

export const commonIt = {
  externalAutoUpdated: 'Aggiornato automaticamente',
} satisfies Record<keyof typeof commonZh, string>

export const commonPl = {
  externalAutoUpdated: 'Zaktualizowano automatycznie',
} satisfies Record<keyof typeof commonZh, string>

export const commonCs = {
  externalAutoUpdated: 'Automaticky aktualizováno',
} satisfies Record<keyof typeof commonZh, string>

export const commonNl = {
  externalAutoUpdated: 'Automatisch bijgewerkt',
} satisfies Record<keyof typeof commonZh, string>

export const commonMs = {
  externalAutoUpdated: 'Dikemas kini automatik',
} satisfies Record<keyof typeof commonZh, string>

export const commonHe = {
  externalAutoUpdated: 'עודכן אוטומטית',
} satisfies Record<keyof typeof commonZh, string>

export const commonHi = {
  externalAutoUpdated: 'स्वतः अपडेट किया गया',
} satisfies Record<keyof typeof commonZh, string>

export const commonZhTw = {
  externalAutoUpdated: '已自動更新',
} satisfies Record<keyof typeof commonZh, string>

export const commonVi = {
  externalAutoUpdated: 'Đã tự động cập nhật',
} satisfies Record<keyof typeof commonZh, string>

export const commonTr = {
  externalAutoUpdated: 'Otomatik güncellendi',
} satisfies Record<keyof typeof commonZh, string>

export const commonHu = {
  externalAutoUpdated: 'Automatikusan frissítve',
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
