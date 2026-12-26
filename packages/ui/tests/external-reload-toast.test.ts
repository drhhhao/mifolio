/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { getCommonStrings, htmlLang, LANGS } from '@mifolio/i18n'
import { ExternalReloadToast, resolveExternalReloadLabel } from '../src/ExternalReloadToast'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  document.documentElement.lang = ''
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  document.documentElement.lang = ''
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

describe('ExternalReloadToast i18n', () => {
  it('renders the localized externalAutoUpdated string across all 23 locales via lang prop', () => {
    expect(LANGS).toHaveLength(23)
    for (const lang of LANGS) {
      act(() => {
        root.render(createElement(ExternalReloadToast, { reloadedAt: 1000, lang }))
      })
      const toast = host.querySelector('.external-reload-toast')
      expect(toast).not.toBeNull()
      const expected = getCommonStrings(lang).externalAutoUpdated
      expect(expected.trim().length).toBeGreaterThan(0)
      expect(toast!.textContent).toBe(expected)
    }
  })

  it('uses Traditional Chinese for zh-TW rather than Simplified Chinese', () => {
    act(() => {
      root.render(createElement(ExternalReloadToast, { reloadedAt: 1000, lang: 'zh-TW' }))
    })
    const toast = host.querySelector('.external-reload-toast')
    expect(toast?.textContent).toBe('已自動更新')
    expect(toast?.textContent).not.toBe('已自动更新')
  })

  it('falls back to document.documentElement.lang when lang prop is omitted', () => {
    for (const lang of LANGS) {
      document.documentElement.lang = htmlLang(lang)
      expect(resolveExternalReloadLabel()).toBe(getCommonStrings(lang).externalAutoUpdated)
    }
  })

  it('upgrades legacy binary hardcoded labels to the active document locale', () => {
    document.documentElement.lang = 'zh-TW'
    expect(resolveExternalReloadLabel(undefined, '已自动更新')).toBe('已自動更新')

    document.documentElement.lang = 'ja-JP'
    expect(resolveExternalReloadLabel(undefined, 'Auto-updated')).toBe('自動更新されました')
  })

  it('preserves explicit custom label overrides', () => {
    document.documentElement.lang = 'ja-JP'
    act(() => {
      root.render(
        createElement(ExternalReloadToast, {
          reloadedAt: 1000,
          lang: 'ja',
          label: 'Synced external edit',
        }),
      )
    })
    const toast = host.querySelector('.external-reload-toast')
    expect(toast?.textContent).toBe('Synced external edit')
  })

  it('stays visible in persistent mode until the right-hand acknowledge button is clicked', () => {
    vi.useFakeTimers()
    const onAck = vi.fn()
    act(() => {
      root.render(
        createElement(ExternalReloadToast, {
          reloadedAt: 1000,
          lang: 'zh',
          onAcknowledge: onAck,
        }),
      )
    })

    act(() => {
      vi.advanceTimersByTime(60_000)
    })

    const toast = host.querySelector('.external-reload-toast--persistent')
    expect(toast).not.toBeNull()
    expect(toast?.querySelector('.external-reload-toast-label')?.textContent).toBe('AI 有过改动')
    const btn = toast?.querySelector<HTMLButtonElement>('.external-reload-toast-ack')
    expect(btn?.textContent).toBe('我知道了')

    act(() => {
      btn?.click()
    })

    expect(onAck).toHaveBeenCalledTimes(1)
    expect(host.querySelector('.external-reload-toast')?.getAttribute('data-state')).toBe('closing')
    act(() => {
      vi.advanceTimersByTime(140)
    })
    expect(host.querySelector('.external-reload-toast')).toBeNull()
    vi.useRealTimers()
  })
})
