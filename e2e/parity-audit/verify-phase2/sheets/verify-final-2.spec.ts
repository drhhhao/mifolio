import { test } from '@playwright/test'
import {
  closeSession,
  focusGrid,
  getCellScreenRect,
  openNewBlankSheets,
  saveResult,
  selectRange,
} from './helpers'

test.describe('Phase 2A Sheets Context Menu Check (C-M13)', () => {
  test('Open cell context menu via right-click and Shift+F10 and dump items', async () => {
    test.setTimeout(60_000)
    const s = await openNewBlankSheets('ctx-check', 'zh')
    const out: Record<string, unknown> = {}
    try {
      await focusGrid(s.sheets)
      await selectRange(s.sheets, 'C3')
      const c3 = await getCellScreenRect(s.sheets, 2, 2)

      // Capture visible text nodes before right-click
      const snapshotPortals = async () =>
        s.sheets.evaluate(() => {
          const allText = [...document.querySelectorAll('div, li, span, button')]
            .filter((el) => {
              const r = el.getBoundingClientRect()
              return r.width > 10 && r.height > 10 && r.y > 100 && el.children.length === 0
            })
            .map((el) => (el as HTMLElement).innerText?.trim())
            .filter(Boolean)
          const bodyChildren = [...document.body.children].map((el) => ({
            tag: el.tagName,
            id: el.id,
            cls: String(el.className),
            textLen: (el as HTMLElement).innerText?.length ?? 0,
            textSample: (el as HTMLElement).innerText?.slice(0, 600) ?? '',
          }))
          return { allTextCount: allText.length, bodyChildren }
        })

      const before = await snapshotPortals()

      // Right-click C3
      await s.sheets.mouse.click(c3.x + c3.width / 2, c3.y + c3.height / 2, { button: 'right' })
      await s.sheets.waitForTimeout(500)
      const afterRightClick = await snapshotPortals()

      // Also try Shift+F10 if right-click didn't open
      await s.sheets.keyboard.press('Escape')
      await s.sheets.waitForTimeout(200)
      await selectRange(s.sheets, 'C3')
      await s.sheets.keyboard.press('Shift+F10')
      await s.sheets.waitForTimeout(500)
      const afterShiftF10 = await snapshotPortals()

      // Also check DOM for any univer-popup / menu / radix portal regardless of y
      const radixOrUniverMenus = await s.sheets.evaluate(() => {
        return [...document.querySelectorAll('[data-radix-popper-content-wrapper], [data-u-comp*="menu"], .univer-menu, [class*="context-menu"]')]
          .map((el) => ({
            tag: el.tagName,
            cls: String(el.className),
            uComp: el.getAttribute('data-u-comp'),
            rect: el.getBoundingClientRect(),
            text: (el as HTMLElement).innerText?.trim(),
          }))
      })

      out.c3 = c3
      out.beforeBodyCount = before.bodyChildren.length
      out.afterRightClickBodyChildren = afterRightClick.bodyChildren.filter((c) => c.id !== 'root')
      out.afterShiftF10BodyChildren = afterShiftF10.bodyChildren.filter((c) => c.id !== 'root')
      out.radixOrUniverMenus = radixOrUniverMenus

      await saveResult('ctx-check.json', out)
    } finally {
      await saveResult('ctx-check.json', out)
      await closeSession(s, 'ctx-check')
    }
  })
})
