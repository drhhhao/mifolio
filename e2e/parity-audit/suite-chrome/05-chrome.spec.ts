/**
 * Status bar, zoom steps, zoom dialog, Ctrl+F1 ribbon collapse, contextual tabs, right-click menus, mini toolbar.
 * Writes results/suite-chrome/chrome.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { resolve } from 'node:path'
import { close, launch, menuCmd, newDoc, record, scrapeTabs, setDialogResponses, shot, type Kind } from './lib'

test.setTimeout(240_000)
const PIC = resolve(__dirname, '../slides-editing/fixtures/pic.png')

async function statusBar(page: Page): Promise<any> {
  return page.evaluate(() => {
    const sb = document.querySelector('footer.status-bar') as HTMLElement | null
    if (!sb) return null
    return Array.from(sb.querySelectorAll<HTMLElement>('button, span.status-item, span.status-mode, .status-msg, input'))
      .filter((e) => e.getBoundingClientRect().width > 0)
      .map((e) => `${e.tagName.toLowerCase()}.${String(e.className).split(' ')[0]}: ${(e.innerText || '').trim()} {${e.getAttribute('aria-label') || e.getAttribute('title') || ''}}`)
  })
}

async function zoomValue(page: Page): Promise<string | null> {
  return page.evaluate(() => (document.querySelector('.zoom-value') as HTMLElement | null)?.innerText?.trim() ?? null)
}

async function visibleMenus(page: Page): Promise<any[]> {
  return page.evaluate(() =>
    Array.from(
      document.querySelectorAll<HTMLElement>('[role="menu"], .ctx-menu, .context-menu, .sheet-tab-menu, .univer-menu, [class*="context-menu"], [data-u-comp*="menu"]'),
    )
      .filter((e) => {
        const r = e.getBoundingClientRect()
        return r.width > 0 && r.height > 0 && !e.parentElement?.closest('[role="menu"], .ctx-menu')
      })
      .map((e) => ({
        cls: String(e.className).slice(0, 60),
        items: Array.from(e.querySelectorAll<HTMLElement>('[role="menuitem"], .ctx-item, li, button'))
          .filter((i) => i.getBoundingClientRect().width > 0 && !i.parentElement?.closest('.ctx-submenu'))
          .map((i) => (i.innerText || i.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim())
          .filter(Boolean),
      })),
  )
}

async function floating(page: Page): Promise<string[]> {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('[class*="mini-toolbar"], [class*="mini-bar"], [class*="floating-toolbar"], [class*="float-bar"], [class*="bubble"], [class*="selection-toolbar"]'))
      .filter((e) => e.getBoundingClientRect().width > 0)
      .map((e) => `${String(e.className).slice(0, 50)}: ${(e.innerText || '').replace(/\s+/g, ' ').slice(0, 120)} [${Array.from(e.querySelectorAll('button')).map((b) => b.getAttribute('aria-label') || b.getAttribute('title') || '').join('|').slice(0, 300)}]`),
  )
}

async function ribbonH(page: Page): Promise<number> {
  return page.evaluate(() => {
    const r = document.querySelector('.ribbon, header.excel-header') as HTMLElement | null
    return r ? Math.round(r.getBoundingClientRect().height) : -1
  })
}

async function gridOrigin(page: Page): Promise<{ x: number; y: number } | null> {
  return page.evaluate(() => {
    for (const c of document.querySelectorAll('canvas')) {
      const r = c.getBoundingClientRect()
      if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
    }
    return null
  })
}

async function center(page: Page, sel: string): Promise<{ x: number; y: number } | null> {
  const b = await page.locator(sel).first().boundingBox().catch(() => null)
  return b ? { x: b.x + b.width / 2, y: b.y + b.height / 2 } : null
}

for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
  test(`status+zoom+collapse ${kind}`, async () => {
    const s = await launch(`sz-${kind}`, 'zh-CN')
    const out: any = {}
    try {
      const p = await newDoc(s, kind)
      out.status = await statusBar(p)
      // zoom +/- buttons
      const zin: (string | null)[] = [await zoomValue(p)]
      for (let i = 0; i < 4; i++) {
        await p.locator('.zoom-btn').nth(1).click()
        await p.waitForTimeout(250)
        zin.push(await zoomValue(p))
      }
      out.zoomInBtn = zin
      const zout: (string | null)[] = []
      for (let i = 0; i < 8; i++) {
        await p.locator('.zoom-btn').nth(0).click()
        await p.waitForTimeout(250)
        zout.push(await zoomValue(p))
      }
      out.zoomOutBtn = zout
      // Ctrl+wheel
      const c = kind === 'docs' ? await center(p, '.editor-scroll') : kind === 'slides' ? await center(p, '.stage-wrap') : await gridOrigin(p)
      if (c) {
        const x = kind === 'sheets' ? c.x + 300 : c.x
        const y = kind === 'sheets' ? c.y + 200 : c.y
        await p.mouse.move(x, y)
        const wheel: (string | null)[] = [await zoomValue(p)]
        await p.keyboard.down('Control')
        for (let i = 0; i < 3; i++) {
          await p.mouse.wheel(0, -100)
          await p.waitForTimeout(300)
          wheel.push(await zoomValue(p))
        }
        for (let i = 0; i < 3; i++) {
          await p.mouse.wheel(0, 100)
          await p.waitForTimeout(300)
          wheel.push(await zoomValue(p))
        }
        await p.keyboard.up('Control')
        out.ctrlWheel = wheel
      }
      // zoom dialog via zoom value
      await p.locator('.zoom-value').click()
      await p.waitForTimeout(600)
      out.zoomDialog = await p.evaluate(() =>
        Array.from(document.querySelectorAll<HTMLElement>('[role="dialog"], .modal, .zoom-dialog'))
          .filter((e) => e.getBoundingClientRect().width > 0)
          .map((e) => e.innerText.replace(/\s+/g, ' ')),
      )
      await shot(s.app, p, `zoomdlg-${kind}`)
      await p.keyboard.press('Escape')
      await p.waitForTimeout(300)
      // ribbon collapse Ctrl+F1 and double-click a tab
      const h0 = await ribbonH(p)
      if (kind === 'docs') await p.locator('.ProseMirror').click()
      await p.keyboard.press('Control+F1')
      await p.waitForTimeout(500)
      const h1 = await ribbonH(p)
      await shot(s.app, p, `ctrlF1-${kind}`)
      await p.keyboard.press('Control+F1')
      await p.waitForTimeout(500)
      const h2 = await ribbonH(p)
      const tabs = await scrapeTabs(p)
      await p.getByText(tabs[1]!, { exact: true }).first().dblclick()
      await p.waitForTimeout(500)
      const h3 = await ribbonH(p)
      await p.getByText(tabs[1]!, { exact: true }).first().dblclick()
      await p.waitForTimeout(500)
      out.collapse = { initial: h0, afterCtrlF1: h1, afterCtrlF1x2: h2, afterDblClickTab: h3, afterDblClickAgain: await ribbonH(p) }
      // Ctrl+Shift+F1 (full-screen ribbon toggle in Word 2013+? and Office "ribbon display options")
      // Alt+Q search focus
      await p.keyboard.press('Alt+q')
      await p.waitForTimeout(300)
      out.altQ = await p.evaluate(() => (document.activeElement as HTMLElement | null)?.className)
      await p.keyboard.type(kind === 'sheets' ? '冻结' : '页边距')
      await p.waitForTimeout(600)
      out.altQResults = await p.evaluate(() =>
        Array.from(document.querySelectorAll<HTMLElement>('.gs-cmd-search-popover [role="option"], .gs-cmd-search-popover li, .gs-cmd-search-popover button'))
          .map((e) => e.innerText.replace(/\s+/g, ' ').trim())
          .slice(0, 12),
      )
      await p.keyboard.press('Escape')
    } finally {
      record('chrome', `status-${kind}`, out)
      await close(s, `sz-${kind}`)
    }
  })
}

test('context menus + contextual tabs docs', async () => {
  const s = await launch('ctx-docs', 'zh-CN')
  const out: any = {}
  try {
    const p = await newDoc(s, 'docs')
    const ed = p.locator('.ProseMirror')
    await ed.click()
    await p.keyboard.type('Hello parity world')
    await p.waitForTimeout(300)
    out.tabsPlain = await scrapeTabs(p)
    // select a word by double click -> mini toolbar?
    const box = await ed.boundingBox()
    await p.mouse.dblclick(box!.x + 100, box!.y + 106)
    await p.waitForTimeout(800)
    out.miniToolbarAfterSelect = await floating(p)
    await shot(s.app, p, 'ctx-docs-select')
    await p.mouse.click(box!.x + 100, box!.y + 106, { button: 'right' })
    await p.waitForTimeout(800)
    out.textMenu = await visibleMenus(p)
    out.miniToolbarWithMenu = await floating(p)
    await shot(s.app, p, 'ctx-docs-text')
    await p.keyboard.press('Escape')
    await p.keyboard.press('End')
    await p.keyboard.press('Enter')
    // table
    await menuCmd(s.app, p, 'menu:command', 'insert-table-grid', '3,3')
    await p.waitForTimeout(600)
    out.tabsTable = await scrapeTabs(p)
    const td = await center(p, '.ProseMirror table td')
    if (td) {
      await p.mouse.click(td.x, td.y, { button: 'right' })
      await p.waitForTimeout(800)
      out.tableMenu = await visibleMenus(p)
      await shot(s.app, p, 'ctx-docs-table')
      await p.keyboard.press('Escape')
    }
    // image
    await p.keyboard.press('Control+End')
    await setDialogResponses(s.app, { open: [PIC] })
    await menuCmd(s.app, p, 'menu:command', 'insert-image')
    await p.waitForTimeout(1500)
    const img = await center(p, '.ProseMirror img')
    if (img) {
      await p.mouse.click(img.x, img.y)
      await p.waitForTimeout(600)
      out.tabsImage = await scrapeTabs(p)
      await p.mouse.click(img.x, img.y, { button: 'right' })
      await p.waitForTimeout(800)
      out.imageMenu = await visibleMenus(p)
      await shot(s.app, p, 'ctx-docs-image')
      await p.keyboard.press('Escape')
    }
  } finally {
    record('chrome', 'ctx-docs', out)
    await close(s, 'ctx-docs')
  }
})

test('context menus + contextual tabs sheets', async () => {
  const s = await launch('ctx-sheets', 'zh-CN')
  const out: any = {}
  try {
    const p = await newDoc(s, 'sheets')
    const g = (await gridOrigin(p))!
    const cell = { x: g.x + 46 + 100, y: g.y + 24 + 30 }
    await p.mouse.click(cell.x, cell.y)
    await p.mouse.click(cell.x, cell.y, { button: 'right' })
    await p.waitForTimeout(800)
    out.cellMenu = await visibleMenus(p)
    out.miniToolbarWithMenu = await floating(p)
    await shot(s.app, p, 'ctx-sheets-cell')
    await p.keyboard.press('Escape')
    await p.mouse.click(g.x + 20, g.y + 24 + 50, { button: 'right' })
    await p.waitForTimeout(800)
    out.rowHeaderMenu = await visibleMenus(p)
    await shot(s.app, p, 'ctx-sheets-row')
    await p.keyboard.press('Escape')
    await p.mouse.click(g.x + 46 + 100, g.y + 10, { button: 'right' })
    await p.waitForTimeout(800)
    out.colHeaderMenu = await visibleMenus(p)
    await shot(s.app, p, 'ctx-sheets-col')
    await p.keyboard.press('Escape')
    // sheet tab
    const tab = await p.evaluate(() => {
      const el = Array.from(document.querySelectorAll<HTMLElement>('footer *, [class*="sheet-tab"]')).find(
        (e) => /^(Sheet1|工作表1)$/.test((e.innerText || '').trim()) && e.children.length <= 1,
      )
      if (!el) return null
      const r = el.getBoundingClientRect()
      return { x: r.x + r.width / 2, y: r.y + r.height / 2, text: el.innerText }
    })
    out.sheetTabName = tab?.text ?? null
    if (tab) {
      await p.mouse.click(tab.x, tab.y, { button: 'right' })
      await p.waitForTimeout(800)
      out.sheetTabMenu = await visibleMenus(p)
      await shot(s.app, p, 'ctx-sheets-tab')
      await p.keyboard.press('Escape')
    }
    // table (format as table) -> contextual tab
    await p.mouse.click(cell.x, cell.y)
    await p.keyboard.type('a')
    await p.keyboard.press('Tab')
    await p.keyboard.type('b')
    await p.keyboard.press('Enter')
    await p.mouse.click(cell.x, cell.y)
    out.tabsPlain = await scrapeTabs(p)
    await p.keyboard.press('Control+t')
    await p.waitForTimeout(1000)
    out.ctrlTUi = await p.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('[role="dialog"], .modal')).filter((e) => e.getBoundingClientRect().width > 0).map((e) => e.innerText.replace(/\s+/g, ' ').slice(0, 300)),
    )
    await p.keyboard.press('Enter')
    await p.waitForTimeout(1000)
    out.tabsAfterTable = await scrapeTabs(p)
    await shot(s.app, p, 'ctx-sheets-table')
  } finally {
    record('chrome', 'ctx-sheets', out)
    await close(s, 'ctx-sheets')
  }
})

test('context menus + contextual tabs slides', async () => {
  const s = await launch('ctx-slides', 'zh-CN')
  const out: any = {}
  try {
    const p = await newDoc(s, 'slides')
    const th = await center(p, '.slide-list .thumb')
    if (th) {
      await p.mouse.click(th.x, th.y, { button: 'right' })
      await p.waitForTimeout(800)
      out.thumbMenu = await visibleMenus(p)
      await shot(s.app, p, 'ctx-slides-thumb')
      await p.keyboard.press('Escape')
    }
    const st = (await p.locator('.stage-wrap .konvajs-content').boundingBox())!
    // empty slide area (bleed corner inside stage)
    await p.mouse.click(st.x + st.width * 0.5, st.y + st.height * 0.93, { button: 'right' })
    await p.waitForTimeout(800)
    out.canvasMenu = await visibleMenus(p)
    await shot(s.app, p, 'ctx-slides-canvas')
    await p.keyboard.press('Escape')
    // title placeholder
    await p.mouse.click(st.x + st.width * 0.5, st.y + st.height * 0.4)
    await p.waitForTimeout(500)
    out.tabsPlaceholder = await scrapeTabs(p)
    await p.mouse.click(st.x + st.width * 0.5, st.y + st.height * 0.4, { button: 'right' })
    await p.waitForTimeout(800)
    out.shapeMenu = await visibleMenus(p)
    out.miniToolbarWithMenu = await floating(p)
    await shot(s.app, p, 'ctx-slides-shape')
    await p.keyboard.press('Escape')
    await p.keyboard.press('Escape')
    // table
    await menuCmd(s.app, p, 'slides:menu', 'insert-table', '3,3')
    await p.waitForTimeout(800)
    out.tableUi = await p.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('[role="dialog"], .modal')).filter((e) => e.getBoundingClientRect().width > 0).map((e) => e.innerText.replace(/\s+/g, ' ').slice(0, 300)),
    )
    await p.keyboard.press('Enter')
    await p.waitForTimeout(800)
    out.tabsTable = await scrapeTabs(p)
    await shot(s.app, p, 'ctx-slides-table')
  } finally {
    record('chrome', 'ctx-slides', out)
    await close(s, 'ctx-slides')
  }
})
