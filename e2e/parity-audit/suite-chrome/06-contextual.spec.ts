/**
 * Contextual tabs (table / picture / shape / chart) + their groups, and object right-click menus.
 * Writes results/suite-chrome/contextual.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { resolve } from 'node:path'
import { clickTab, close, launch, menuCmd, newDoc, record, scrapeBody, scrapeTabs, shot } from './lib'

test.setTimeout(240_000)
const PIC = resolve(__dirname, '../slides-editing/fixtures/pic.png')

async function ctxTabs(page: Page): Promise<any> {
  const all = await scrapeTabs(page)
  const ctx = await page.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('.ribbon-ctx-tabs > button, .ribbon-ctx-track > button, nav.ribbon-tabs > button.contextual')).map((b) => b.innerText.trim()),
  )
  const bodies: any = {}
  for (const t of ctx) {
    await clickTab(page, t)
    bodies[t] = await scrapeBody(page)
  }
  return { all, ctx, bodies }
}

async function menus(page: Page): Promise<any[]> {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('.ctx-menu, section.univer-popup, .sheet-tab-menu, [role="menu"]'))
      .filter((e) => {
        const r = e.getBoundingClientRect()
        return r.width > 0 && r.height > 0 && r.x > -1000
      })
      .map((e) => (e.innerText || '').replace(/\n+/g, ' | ').slice(0, 800)),
  )
}

async function pickFile(page: Page, trigger: () => Promise<void>): Promise<boolean> {
  const fc = page.waitForEvent('filechooser', { timeout: 6000 }).catch(() => null)
  await trigger()
  const chooser = await fc
  if (!chooser) return false
  await chooser.setFiles(PIC)
  await page.waitForTimeout(1500)
  return true
}

async function clickByLabel(page: Page, label: string): Promise<boolean> {
  return page.evaluate((l) => {
    const b = Array.from(document.querySelectorAll<HTMLElement>('button')).find(
      (x) => (x.getAttribute('aria-label') || x.getAttribute('title') || x.innerText || '').trim() === l && x.getBoundingClientRect().width > 0,
    )
    b?.click()
    return !!b
  }, label)
}

test('contextual docs', async () => {
  const s = await launch('cx-docs')
  const out: any = {}
  try {
    const p = await newDoc(s, 'docs')
    await p.locator('.ProseMirror').click()
    await p.keyboard.type('x')
    await menuCmd(s.app, p, 'menu:command', 'insert-table-grid', '3,3')
    await p.waitForTimeout(600)
    out.table = await ctxTabs(p)
    await p.keyboard.press('Control+End')
    await p.keyboard.press('Enter')
    out.pickedImage = await pickFile(p, () => menuCmd(s.app, p, 'menu:command', 'insert-image'))
    const img = await p.locator('.ProseMirror img').first().boundingBox().catch(() => null)
    if (img) {
      await p.mouse.click(img.x + img.width / 2, img.y + img.height / 2)
      await p.waitForTimeout(600)
      out.image = await ctxTabs(p)
      await p.mouse.click(img.x + img.width / 2, img.y + img.height / 2, { button: 'right' })
      await p.waitForTimeout(700)
      out.imageMenu = await menus(p)
      await shot(s.app, p, 'cx-docs-image')
      await p.keyboard.press('Escape')
    }
  } finally {
    record('contextual', 'docs', out)
    await close(s, 'cx-docs')
  }
})

test('contextual sheets', async () => {
  const s = await launch('cx-sheets')
  const out: any = {}
  try {
    const p = await newDoc(s, 'sheets')
    const g = await p.evaluate(() => {
      for (const c of document.querySelectorAll('canvas')) {
        const r = c.getBoundingClientRect()
        if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
      }
      return null
    })
    const at = (c: number, r: number) => ({ x: g!.x + 46 + 69 * c + 30, y: g!.y + 24 + 20 * r + 10 })
    // data A1:B3
    await p.mouse.click(at(0, 0).x, at(0, 0).y)
    for (const v of ['名称', '值']) {
      await p.keyboard.type(v)
      await p.keyboard.press('Tab')
    }
    await p.keyboard.press('Enter')
    for (const [a, b] of [['a', '1'], ['b', '2']]) {
      await p.keyboard.type(a!)
      await p.keyboard.press('Tab')
      await p.keyboard.type(b!)
      await p.keyboard.press('Enter')
    }
    await p.mouse.click(at(0, 0).x, at(0, 0).y)
    await p.mouse.click(at(1, 2).x, at(1, 2).y, { modifiers: ['Shift'] })
    await clickTab(p, '插入')
    out.tableBtn = await clickByLabel(p, '表格')
    await p.waitForTimeout(900)
    out.tableDialog = await p.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('[role="dialog"], .modal')).filter((e) => e.getBoundingClientRect().width > 0).map((e) => e.innerText.replace(/\s+/g, ' ').slice(0, 300)),
    )
    await shot(s.app, p, 'cx-sheets-tabledlg')
    await p.keyboard.press('Enter')
    await p.waitForTimeout(900)
    await p.mouse.click(at(0, 1).x, at(0, 1).y)
    await p.waitForTimeout(500)
    out.table = await ctxTabs(p)
    // chart
    await p.mouse.click(at(0, 0).x, at(0, 0).y)
    await p.mouse.click(at(1, 2).x, at(1, 2).y, { modifiers: ['Shift'] })
    await clickTab(p, '插入')
    out.chartBtn = await clickByLabel(p, '柱形图 — 基于当前选区')
    await p.waitForTimeout(1200)
    out.chart = await ctxTabs(p)
    await shot(s.app, p, 'cx-sheets-chart')
  } finally {
    record('contextual', 'sheets', out)
    await close(s, 'cx-sheets')
  }
})

test('contextual slides', async () => {
  const s = await launch('cx-slides')
  const out: any = {}
  try {
    const p = await newDoc(s, 'slides')
    const st = (await p.locator('.stage-wrap .konvajs-content').boundingBox())!
    await menuCmd(s.app, p, 'slides:menu', 'insert-shape', 'rect')
    await p.mouse.click(st.x + st.width * 0.3, st.y + st.height * 0.78)
    await p.waitForTimeout(800)
    out.shape = await ctxTabs(p)
    await p.mouse.click(st.x + st.width * 0.3 + 5, st.y + st.height * 0.78 + 5, { button: 'right' })
    await p.waitForTimeout(700)
    out.shapeMenu = await menus(p)
    await shot(s.app, p, 'cx-slides-shapemenu')
    await p.keyboard.press('Escape')
    await p.keyboard.press('Escape')
    await p.keyboard.press('Escape')
    // empty canvas right-click (deselected)
    await p.mouse.click(st.x + 5, st.y + 5)
    await p.mouse.click(st.x + st.width * 0.85, st.y + st.height * 0.6, { button: 'right' })
    await p.waitForTimeout(700)
    out.emptyMenu = await menus(p)
    await p.keyboard.press('Escape')
    // picture
    out.picked = await pickFile(p, () => menuCmd(s.app, p, 'slides:menu', 'insert-picture'))
    await p.waitForTimeout(800)
    out.picture = await ctxTabs(p)
    await shot(s.app, p, 'cx-slides-picture')
    // table
    await p.keyboard.press('Escape')
    await menuCmd(s.app, p, 'slides:menu', 'insert-table', '3,3')
    await p.waitForTimeout(500)
    await p.keyboard.press('Enter')
    await p.waitForTimeout(900)
    out.table = await ctxTabs(p)
    await shot(s.app, p, 'cx-slides-table')
  } finally {
    record('contextual', 'slides', out)
    await close(s, 'cx-slides')
  }
})
