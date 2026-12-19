import { describe, expect, it } from 'vitest'
import { COMMON_STRINGS, getCommonStrings, LANGS, tCommon } from '../src/index'

describe('shared common strings (externalAutoUpdated)', () => {
  it('defines a non-empty localized externalAutoUpdated label for all 23 locales', () => {
    expect(LANGS).toHaveLength(23)
    for (const lang of LANGS) {
      const value = getCommonStrings(lang).externalAutoUpdated
      expect(typeof value).toBe('string')
      expect(value.trim().length).toBeGreaterThan(0)
      expect(tCommon(lang, 'externalAutoUpdated')).toBe(value)
      expect(COMMON_STRINGS[lang].externalAutoUpdated).toBe(value)
      if (lang !== 'en') {
        expect(value).not.toBe('Auto-updated')
      }
    }
  })

  it('distinguishes Traditional Chinese (zh-TW) from Simplified Chinese (zh)', () => {
    expect(tCommon('zh', 'externalAutoUpdated')).toBe('已自动更新')
    expect(tCommon('zh-TW', 'externalAutoUpdated')).toBe('已自動更新')
    expect(tCommon('zh-TW', 'externalAutoUpdated')).not.toBe('已自动更新')
    expect(tCommon('en', 'externalAutoUpdated')).toBe('Auto-updated')
    expect(tCommon('ja', 'externalAutoUpdated')).toBe('自動更新されました')
    expect(tCommon('ko', 'externalAutoUpdated')).toBe('자동 업데이트됨')
  })
})
