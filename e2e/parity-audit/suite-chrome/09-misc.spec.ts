/**
 * File menu contents (all apps), Sheets print dialog, Sheets status-bar aggregates.
 * Writes results/suite-chrome/misc.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { close, launch, newDoc, record, shot, type Kind } from './lib'

test.setTimeout(240_000)

async function visible(page: Page, sel: string): Promise<string[]> {
  return page.evaluate(
    (q) =>
      Array.from(document.querySelectorAll<HTMLElement>(q))
        .filter((e) => e.getBoundingClientRect().width > 0)
        .map((e) => (e.innerText || '').replace(/\n+/g, ' | ').slice(0, 2500)),
    sel,
  )
}

test('file menus + sheets print + status aggregates', async () => {
  const s = await launch('misc')
  const out: any = {}
  try {
    for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
      const p = await newDoc(s, kind)
      await p.evaluate(() => (document.querySelector('.ribbon-tab-file') as HTMLElement | null)?.click())
      await p.waitForTimeout(800)
      out[`fileMenu-${kind}`] = await visible(p, '.file-menu, .backstage, [role="menu"]')
      await shot(s.app, p, `filemenu-${kind}`)
      await p.keyboard.press('Escape')
      await p.mouse.click(5, 300)
      await p.waitForTimeout(300)
      if (kind === 'sheets') {
        await p.evaluate(() => {
          const api = (window as any).__mifolioDebug.univerAPI
          const ws = api.getActiveWorkbook().getActiveSheet()
          ws.getRange('A1:A3').setValues([[1], [2], ['x']])
          ws.getRange('A1:A3').activate()
        })
        await p.waitForTimeout(500)
        const g = await p.evaluate(() => {
          for (const c of document.querySelectorAll('canvas')) {
            const r = c.getBoundingClientRect()
            if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
          }
          return null
        })
        await p.mouse.click(g!.x + 46 + 30, g!.y + 24 + 10)
        await p.keyboard.press('Shift+ArrowDown')
        await p.keyboard.press('Shift+ArrowDown')
        await p.waitForTimeout(800)
        out.sheetsStatusWithSelection = await visible(p, 'footer')
        await p.evaluate(() => {
          const b = Array.from(document.querySelectorAll<HTMLElement>('.gs-qat button')).find((x) => (x.getAttribute('aria-label') || '').startsWith('打印'))
          b?.click()
        })
        await p.waitForTimeout(1500)
        out.sheetsPrint = await visible(p, '[role="dialog"], .modal, .print-dialog')
        await shot(s.app, p, 'print-sheets')
        await p.keyboard.press('Escape')
      }
      if (kind === 'docs') {
        await p.locator('.ProseMirror').click()
        await p.keyboard.press('Control+p')
        await p.waitForTimeout(1500)
        await shot(s.app, p, 'print-docs')
        await p.keyboard.press('Escape')
      }
    }
  } finally {
    record('misc', 'all', out)
    await close(s, 'misc')
  }
})
